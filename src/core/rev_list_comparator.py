"""DMT/PMT Design Rev List Importer, SAP R3 Rev Comparator, and BOM Sheet Injector.

Compares Engineering Design Rev Lists (e.g., Leo DMT Rev List with `先行組立 Rev` and
`本生産 Rev`) against actual SAP R3 `RevLev` inside `BOM_*.xlsm` workbooks:
1. Parses multi-sheet Design Rev List workbooks (defaulting to body + packing sheets,
   skipping revision history and integrated/archive sheets) in read-only mode.
2. Reads SAP R3 `RevLev` and optional CTTT member ownership from `BOM_*.xlsm` in read-only mode.
3. Matches machine variant matrix columns (`T10...` <-> `110...`) to scope per-machine parts.
4. Injects a dynamic formula-driven `Rev_List` sheet into `BOM_*.xlsm` via Excel COM
   (preserving VBA & PivotTables) with deterministic `openpyxl(keep_vba=True)` fallback.
"""

from __future__ import annotations

from collections import defaultdict
from dataclasses import dataclass, field
import logging
import os
from pathlib import Path
import re
from typing import Any

import openpyxl
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from src.core.path_utils import safe_exists, safe_is_file

logger = logging.getLogger(__name__)

REV_LIST_SHEET_NAME = "Rev_List"

_SKIP_SHEET_TOKENS = ("改訂履歴", "履歴", "history", "統合済", "sheet1")
_PART_CODE_HEADERS = (
    "品番",
    "PART CODE",
    "PART NO",
    "PART NO.",
    "COMPONENT NO.",
    "COMPONENT NO",
    "ITEM ID",
    "MÃ LINH KIỆN",
)
_MACHINE_COL_RE = re.compile(r"^(?:T10|T20|110|120)[A-Z0-9]{6,10}$")
_MACHINE_EXTRACT_RE = re.compile(r"(?:110|120|T10|T20)[A-Z0-9]{6,10}")


# ---------------------------------------------------------------------------
# Normalization & matching helpers
# ---------------------------------------------------------------------------


def normalize_part_code(val: Any) -> str:
    """Normalize part codes across Rev List, SAP R3, and CTTT sheets."""
    from src.core.number_utils import normalize_part_code_str

    return normalize_part_code_str(val)


def _rev_max(rev_a: str, rev_b: str) -> str:
    """Compare two normalized Rev strings numerically when both are digits ('100' > '99')."""
    if not rev_a:
        return rev_b
    if not rev_b:
        return rev_a
    if rev_a.isdigit() and rev_b.isdigit():
        return rev_a if int(rev_a) >= int(rev_b) else rev_b
    return max(rev_a, rev_b)


def normalize_rev_value(val: Any) -> str:
    """Normalize revision strings ('1', 1.0, '01' -> '01'; 'aa' -> 'AA'; '-' -> '')."""
    if val is None:
        return ""
    if isinstance(val, bool):
        return ""
    if isinstance(val, int):
        return f"{val:02d}"
    if isinstance(val, float):
        if val != val:  # NaN
            return ""
        if abs(val - round(val)) < 1e-6:
            return f"{int(round(val)):02d}"
        return str(val).strip().upper()

    raw = str(val).strip()
    if not raw or raw in ("-", "--", "N/A", "#N/A", "NONE", "NULL"):
        return ""
    if raw.isdigit():
        return f"{int(raw):02d}"
    if re.fullmatch(r"\d+\.0+", raw):
        return f"{int(float(raw)):02d}"
    return raw.upper()


def _to_float(val: Any, default: float = 0.0) -> float:
    if val is None or isinstance(val, bool):
        return default
    if isinstance(val, (int, float)):
        return float(val) if val == val else default
    txt = str(val).strip().replace(",", "")
    if not txt or txt.startswith("="):
        return default
    try:
        return float(txt)
    except ValueError:
        return default


def _cell_at(row: tuple[Any, ...], col_idx_1based: int | None) -> Any:
    if col_idx_1based is None or col_idx_1based <= 0:
        return None
    idx0 = col_idx_1based - 1
    return row[idx0] if idx0 < len(row) else None


def extract_machine_code_from_bom_path(bom_path: Path | str, r3_material: str = "") -> str:
    """Resolve machine model code from R3 Material metadata or `BOM_<Code>.xlsm` filename."""
    clean_mat = normalize_part_code(r3_material)
    if clean_mat and _MACHINE_EXTRACT_RE.search(clean_mat):
        return clean_mat

    stem = Path(bom_path).stem.strip().upper()
    if stem.startswith("BOM_"):
        stem = stem[4:]
    elif stem.startswith("BOM "):
        stem = stem[4:]
    m = _MACHINE_EXTRACT_RE.search(stem)
    return m.group(0) if m else stem


def match_machine_column(bom_machine_code: str, machine_columns: list[str]) -> str | None:
    """Match BOM machine code (`110C213NL1`) to Rev List matrix column (`T10C213NL1`)."""
    code = normalize_part_code(bom_machine_code)
    if not code or not machine_columns:
        return None

    norm_cols = {normalize_part_code(c): c for c in machine_columns if normalize_part_code(c)}
    if code in norm_cols:
        return norm_cols[code]

    # Swap KDTVN finished-good prefix `110` <-> R&D/DMT prefix `T10` (or `120` <-> `T20`)
    alt_candidates = []
    if code.startswith("110"):
        alt_candidates.append("T10" + code[3:])
    elif code.startswith("T10"):
        alt_candidates.append("110" + code[3:])
    if code.startswith("120"):
        alt_candidates.append("T20" + code[3:])
    elif code.startswith("T20"):
        alt_candidates.append("120" + code[3:])

    for cand in alt_candidates:
        if cand in norm_cols:
            return norm_cols[cand]

    # Unique suffix fallback (last 7 chars, e.g. C213NL1) when unambiguously unique
    if len(code) >= 9:
        suffix = code[3:]
        suffix_hits = [orig for norm, orig in norm_cols.items() if len(norm) >= 9 and norm[3:] == suffix]
        if len(suffix_hits) == 1:
            return suffix_hits[0]

    return None


# ---------------------------------------------------------------------------
# Dataclasses
# ---------------------------------------------------------------------------


@dataclass
class RevListMetadata:
    """Metadata and available sheet/machine axes of a Design Rev List workbook."""

    title: str = ""
    version: str = ""
    issued_date: str = ""
    author: str = ""
    change_note: str = ""
    source_path: Path | None = None
    loaded_sheets: list[str] = field(default_factory=list)
    all_data_sheets: list[str] = field(default_factory=list)
    machine_columns: list[str] = field(default_factory=list)


@dataclass
class RevListItem:
    """Single canonical part requirement extracted from Design Rev List sheets."""

    part_code: str
    part_name: str
    source_sheet: str
    unit: str
    design_rev_pre: str
    design_rev_main: str
    pre_diff_main: bool
    checker: str = ""
    rework_flag: str = ""
    notes: str = ""
    machine_qtys: dict[str, float] = field(default_factory=dict)
    machine_revs: dict[str, tuple[str, str]] = field(default_factory=dict)
    machine_rev_conflicts: dict[str, str] = field(default_factory=dict)
    has_rev_conflict: bool = False
    conflict_detail: str = ""

    def rev_for_mode(self, rev_mode: str) -> str:
        """Return target design Rev for `main` (本生産) or `pre` (先行組立)."""
        if rev_mode == "pre":
            return self.design_rev_pre or self.design_rev_main
        return self.design_rev_main


@dataclass
class ParsedRevList:
    """Complete parsed representation of a Design Rev List workbook."""

    metadata: RevListMetadata
    items_by_code: dict[str, RevListItem] = field(default_factory=dict)
    raw_row_count: int = 0


@dataclass
class R3PartRevInfo:
    """Aggregated SAP R3 revision & quantity info for one component code."""

    part_code: str
    part_name: str
    rev_r3: str
    qty: float
    row_count: int = 1
    multi_rev: bool = False
    all_revs: list[str] = field(default_factory=list)


@dataclass
class R3SheetLayout:
    """Detected R3 and CTTT sheet geometry for dynamic Excel formula generation."""

    sheet_name: str = "R3"
    code_col: int = 5
    rev_col: int = 7
    desc_col: int = 8
    qty_col: int = 10
    start_row: int = 12
    last_row: int = 12
    material_code: str = ""
    cttt_sheet_name: str = ""
    cttt_code_col: int = 3
    cttt_pic_col: int = 6
    cttt_start_row: int = 3
    cttt_last_row: int = 3


@dataclass
class RevCompareRow:
    """Single comparison row rendered in UI and exported summaries."""

    part_code: str
    part_name: str
    source_sheet: str
    unit: str
    design_rev_pre: str
    design_rev_main: str
    target_design_rev: str
    pre_diff_main: bool
    r3_rev: str
    r3_qty: float | None
    rev_list_machine_qty: float | None
    status: str  # OK | NG_REV_MISMATCH | NG_R3_REV_BLANK | ONLY_IN_REV_LIST | BLANK_DESIGN_REV | ONLY_IN_R3
    delta_kind: str  # "" | r3_older | r3_newer | alpha_diff | r3_blank | conflict | r3_multi_rev
    checker: str = ""
    cttt_members: str = ""
    rework_flag: str = ""
    notes: str = ""
    has_rev_conflict: bool = False


@dataclass
class RevCompareReport:
    """Full comparison result for one BOM workbook vs one Design Rev List."""

    bom_path: Path
    rev_list_path: Path
    rev_mode: str  # "main" | "pre"
    machine_code: str
    matched_machine_col: str | None
    filter_by_machine: bool
    rev_list_meta: RevListMetadata
    r3_layout: R3SheetLayout
    rows: list[RevCompareRow] = field(default_factory=list)
    kpi: dict[str, int] = field(default_factory=dict)


@dataclass
class RevSheetInjectResult:
    """Outcome summary of injecting `Rev_List` sheet into a BOM workbook."""

    bom_path: Path
    sheet_name: str = REV_LIST_SHEET_NAME
    rows_written: int = 0
    ok_count: int = 0
    ng_count: int = 0
    only_rev_list_count: int = 0
    matched_machine_col: str | None = None
    used_excel_com: bool = False
    error: str = ""


# ---------------------------------------------------------------------------
# Design Rev List parser
# ---------------------------------------------------------------------------


def _parse_revision_history_meta(wb: openpyxl.Workbook, meta: RevListMetadata) -> None:
    """Extract document title, latest version, date, and change summary from `改訂履歴`."""
    hist_name = next((s for s in wb.sheetnames if "履歴" in s or "HISTORY" in s.upper()), None)
    if not hist_name:
        return

    ws = wb[hist_name]
    date_col, ver_col, author_col, note_col = 2, 3, 4, 5
    header_row = None

    for r_idx, row in enumerate(ws.iter_rows(min_row=1, max_row=15, max_col=10, values_only=True), start=1):
        row_u = [str(v or "").strip().upper() for v in row]
        if not meta.title:
            for val in row:
                txt = str(val or "").strip()
                if txt and ("REV" in txt.upper() or "LIST" in txt.upper() or "BOM" in txt.upper()):
                    meta.title = txt
                    break
        if any("VER" in c for c in row_u) and any("日付" in c or "DATE" in c for c in row_u):
            header_row = r_idx
            for c_i, cell_u in enumerate(row_u, start=1):
                if "日付" in cell_u or "DATE" in cell_u:
                    date_col = c_i
                elif "VER" in cell_u or "REV" in cell_u:
                    ver_col = c_i
                elif "担当" in cell_u or "AUTHOR" in cell_u:
                    author_col = c_i
                elif "内容" in cell_u or "NOTE" in cell_u:
                    note_col = c_i
            break

    if header_row is None:
        return

    latest: tuple[str, str, str, str] | None = None
    for row in ws.iter_rows(min_row=header_row + 1, max_row=header_row + 60, max_col=10, values_only=True):
        ver_val = str(_cell_at(row, ver_col) or "").strip()
        dt_raw = _cell_at(row, date_col)
        if not ver_val and dt_raw is None:
            continue
        dt_str = dt_raw.strftime("%Y-%m-%d") if hasattr(dt_raw, "strftime") else str(dt_raw or "").strip()
        auth_str = str(_cell_at(row, author_col) or "").strip()
        note_str = str(_cell_at(row, note_col) or "").strip()
        latest = (ver_val, dt_str, auth_str, note_str)

    if latest:
        meta.version, meta.issued_date, meta.author, meta.change_note = latest


def _detect_rev_sheet_columns(ws: Any) -> tuple[int, dict[str, int | None], dict[int, str]] | None:
    """Detect header row, field columns, and machine matrix columns in a Rev List sheet."""
    header_rows: list[list[str]] = []
    for row in ws.iter_rows(min_row=1, max_row=10, max_col=80, values_only=True):
        header_rows.append([str(v or "").strip() for v in row])

    header_idx0: int | None = None
    code_col: int | None = None
    for r_i, r_vals in enumerate(header_rows):
        for c_i, txt in enumerate(r_vals, start=1):
            u = txt.upper()
            if u in _PART_CODE_HEADERS:
                header_idx0 = r_i
                code_col = c_i
                break
        if header_idx0 is not None:
            break

    if header_idx0 is None or code_col is None:
        return None

    hdr = header_rows[header_idx0]
    cols: dict[str, int | None] = {
        "unit": None,
        "code": code_col,
        "name": None,
        "pre_rev": None,
        "main_rev": None,
        "fallback_rev": None,
        "notes": None,
        "rework": None,
        "checker": None,
    }

    for c_i, raw_txt in enumerate(hdr, start=1):
        compact = re.sub(r"\s+", "", raw_txt).upper()
        if not compact:
            continue
        if cols["unit"] is None and ("ユニット" in compact or compact == "UNIT"):
            cols["unit"] = c_i
        elif cols["name"] is None and (
            "品名" in compact
            or "品目テキスト" in compact
            or "品目ﾃｷｽﾄ" in compact
            or "部品名" in compact
            or compact in ("PARTNAME", "ITEMNAME", "DESCRIPTION", "OBJECTDESCRIPTION", "TÊNLINHKIỆN")
        ):
            cols["name"] = c_i
        elif cols["pre_rev"] is None and ("先行" in compact and "REV" in compact):
            cols["pre_rev"] = c_i
        elif cols["main_rev"] is None and ("本生産" in compact and "REV" in compact):
            cols["main_rev"] = c_i
        elif cols["fallback_rev"] is None and compact in ("REV", "REV.", "DESIGNREV"):
            cols["fallback_rev"] = c_i
        elif cols["notes"] is None and c_i <= 16 and (
            "備考" in compact or "NOTE" in compact or "GHICHÚ" in compact or "GHICHU" in compact
        ):
            cols["notes"] = c_i
        elif cols["rework"] is None and ("リワーク" in compact or "REWORK" in compact):
            cols["rework"] = c_i
        elif cols["checker"] is None and ("確認者" in compact or compact in ("CHECKER", "PIC", "PHỤTRÁCH")):
            cols["checker"] = c_i

    if cols["pre_rev"] is None and cols["main_rev"] is None and cols["fallback_rev"] is not None:
        cols["main_rev"] = cols["fallback_rev"]
        cols["pre_rev"] = cols["fallback_rev"]
    elif cols["main_rev"] is None and cols["pre_rev"] is not None:
        cols["main_rev"] = cols["pre_rev"]
    elif cols["pre_rev"] is None and cols["main_rev"] is not None:
        cols["pre_rev"] = cols["main_rev"]

    min_mach_col = max([c for c in (cols["checker"], cols["code"], cols["name"], cols["main_rev"]) if c] or [12]) + 1
    machine_cols: dict[int, str] = {}
    for c_i, raw_txt in enumerate(hdr, start=1):
        if c_i < min_mach_col:
            continue
        cand = raw_txt.strip().upper()
        if _MACHINE_COL_RE.match(cand):
            machine_cols[c_i] = cand

    return header_idx0 + 1, cols, machine_cols


def _should_skip_sheet_by_default(sheet_name: str) -> bool:
    low = sheet_name.strip().lower()
    return any(tok in low for tok in _SKIP_SHEET_TOKENS)


def parse_rev_list_workbook(
    rev_list_path: str | Path,
    selected_sheets: list[str] | None = None,
) -> ParsedRevList:
    """Parse DMT/PMT Design Rev List workbook into deduplicated items + machine matrix."""
    src = Path(rev_list_path)
    if not safe_is_file(src):
        raise FileNotFoundError(f"Rev List file not found: {src}")

    wb = openpyxl.load_workbook(str(src), read_only=True, data_only=True)
    meta = RevListMetadata(source_path=src)
    try:
        _parse_revision_history_meta(wb, meta)

        # Inspect sheets to discover all tables carrying part codes (`品番`)
        detected: dict[str, tuple[int, dict[str, int | None], dict[int, str]]] = {}
        for sname in wb.sheetnames:
            ws = wb[sname]
            info = _detect_rev_sheet_columns(ws)
            if info is not None:
                detected[sname] = info

        meta.all_data_sheets = list(detected.keys())
        if not meta.all_data_sheets:
            raise ValueError("No sheet containing '品番' / 'Part Code' column found in Rev List workbook.")

        if selected_sheets:
            target_sheets = [s for s in selected_sheets if s in detected]
        else:
            target_sheets = [s for s in meta.all_data_sheets if not _should_skip_sheet_by_default(s)]
            if not target_sheets:
                target_sheets = list(meta.all_data_sheets)

        meta.loaded_sheets = target_sheets
        all_machines_ordered: list[str] = []
        seen_mach: set[str] = set()
        items_by_code: dict[str, RevListItem] = {}
        raw_row_count = 0

        for sname in target_sheets:
            hdr_row_1based, cols, machine_cols = detected[sname]
            for m_code in machine_cols.values():
                if m_code not in seen_mach:
                    seen_mach.add(m_code)
                    all_machines_ordered.append(m_code)

            ws = wb[sname]
            max_c = max([c for c in cols.values() if c is not None] + list(machine_cols.keys()) + [1])
            code_col = cols["code"] or 4
            empty_streak = 0

            for row in ws.iter_rows(min_row=hdr_row_1based + 1, max_col=max_c, values_only=True):
                part_code = normalize_part_code(_cell_at(row, code_col))
                if not part_code or part_code == "NONE":
                    empty_streak += 1
                    if empty_streak >= 150:
                        break
                    continue
                if part_code in ("品番", "PART CODE", "PART NO"):
                    # Repeated secondary header block inside sheet
                    continue
                empty_streak = 0
                raw_row_count += 1

                raw_unit = str(_cell_at(row, cols["unit"]) or "").strip()
                unit = raw_unit or sname
                part_name = str(_cell_at(row, cols["name"]) or "").strip()
                rev_pre = normalize_rev_value(_cell_at(row, cols["pre_rev"]))
                rev_main = normalize_rev_value(_cell_at(row, cols["main_rev"]))
                checker = str(_cell_at(row, cols["checker"]) or "").strip()
                rework = str(_cell_at(row, cols["rework"]) or "").strip()
                notes = str(_cell_at(row, cols["notes"]) or "").strip()

                row_mach_qtys: dict[str, float] = {}
                for c_idx, m_code in machine_cols.items():
                    q = _to_float(_cell_at(row, c_idx), default=0.0)
                    if q > 0:
                        row_mach_qtys[m_code] = q

                existing = items_by_code.get(part_code)
                row_mach_revs = {
                    m_code: (rev_pre, rev_main)
                    for m_code, q in row_mach_qtys.items()
                    if q > 0
                }
                if existing is None:
                    items_by_code[part_code] = RevListItem(
                        part_code=part_code,
                        part_name=part_name,
                        source_sheet=sname,
                        unit=unit,
                        design_rev_pre=rev_pre,
                        design_rev_main=rev_main,
                        pre_diff_main=(bool(rev_pre and rev_main and rev_pre != rev_main)),
                        checker=checker,
                        rework_flag=rework,
                        notes=notes,
                        machine_qtys=row_mach_qtys,
                        machine_revs=row_mach_revs,
                    )
                else:
                    # Record machine-scoped Revs & per-machine conflicts before merging across machines
                    for m_code, (m_pre, m_main) in row_mach_revs.items():
                        prev_m = existing.machine_revs.get(m_code)
                        if prev_m is None:
                            existing.machine_revs[m_code] = (m_pre, m_main)
                        else:
                            if prev_m[1] and m_main and prev_m[1] != m_main:
                                existing.machine_rev_conflicts[m_code] = f"{prev_m[1]} / {m_main}"
                            elif prev_m[0] and m_pre and prev_m[0] != m_pre:
                                existing.machine_rev_conflicts.setdefault(m_code, f"{prev_m[0]} / {m_pre}")
                            existing.machine_revs[m_code] = (
                                _rev_max(prev_m[0], m_pre) if (prev_m[0] and m_pre) else (prev_m[0] or m_pre),
                                _rev_max(prev_m[1], m_main) if (prev_m[1] and m_main) else (prev_m[1] or m_main),
                            )

                    # Merge duplicate part_code occurrences:
                    # Prefer non-blank Rev over blank Rev; record genuine conflicts (e.g. 01 vs 02)
                    if existing.design_rev_main and rev_main and existing.design_rev_main != rev_main:
                        existing.has_rev_conflict = True
                        existing.conflict_detail = f"{existing.design_rev_main} / {rev_main}"
                        existing.design_rev_main = _rev_max(existing.design_rev_main, rev_main)
                    elif not existing.design_rev_main and rev_main:
                        existing.design_rev_main = rev_main

                    if existing.design_rev_pre and rev_pre and existing.design_rev_pre != rev_pre:
                        existing.has_rev_conflict = True
                        if not existing.conflict_detail:
                            existing.conflict_detail = f"{existing.design_rev_pre} / {rev_pre}"
                        existing.design_rev_pre = _rev_max(existing.design_rev_pre, rev_pre)
                    elif not existing.design_rev_pre and rev_pre:
                        existing.design_rev_pre = rev_pre

                    existing.pre_diff_main = bool(
                        existing.design_rev_pre
                        and existing.design_rev_main
                        and existing.design_rev_pre != existing.design_rev_main
                    )
                    if not existing.part_name and part_name:
                        existing.part_name = part_name
                    if not existing.unit or existing.unit == existing.source_sheet:
                        if raw_unit:
                            existing.unit = raw_unit
                    if not existing.checker and checker:
                        existing.checker = checker
                    if rework and rework not in existing.rework_flag:
                        existing.rework_flag = f"{existing.rework_flag}; {rework}".strip("; ")
                    if notes and notes not in existing.notes:
                        existing.notes = f"{existing.notes}; {notes}".strip("; ")
                    for m_code, q in row_mach_qtys.items():
                        existing.machine_qtys[m_code] = existing.machine_qtys.get(m_code, 0.0) + q

        meta.machine_columns = all_machines_ordered
        return ParsedRevList(
            metadata=meta,
            items_by_code=items_by_code,
            raw_row_count=raw_row_count,
        )
    finally:
        wb.close()


# ---------------------------------------------------------------------------
# BOM R3 + CTTT reader
# ---------------------------------------------------------------------------


def read_r3_revs_from_bom(
    bom_path: str | Path,
) -> tuple[dict[str, R3PartRevInfo], R3SheetLayout, dict[str, list[str]]]:
    """Read SAP R3 `RevLev` per part code + layout metadata + optional CTTT member names."""
    path = Path(bom_path)
    if not safe_is_file(path):
        raise FileNotFoundError(f"BOM workbook not found: {path}")

    wb = openpyxl.load_workbook(str(path), read_only=True, data_only=True)
    try:
        r3_name = next((s for s in wb.sheetnames if s.strip().upper() == "R3"), None)
        if r3_name is None:
            r3_name = wb.sheetnames[0] if wb.sheetnames else "R3"

        ws_r3 = wb[r3_name]
        layout = R3SheetLayout(sheet_name=r3_name)

        start_row = 2
        detected_cs12 = False
        for idx, row in enumerate(ws_r3.iter_rows(min_row=1, max_row=14, max_col=20, values_only=True), start=1):
            row_u = [str(v or "").strip().upper() for v in row]
            # SAP CS12 metadata row: `Material` ... `<machine_code>`
            if row_u and row_u[0] == "MATERIAL" and not layout.material_code:
                for val in row[1:]:
                    txt = normalize_part_code(val)
                    if txt:
                        layout.material_code = txt
                        break

            if any("COMPONENT NO" in c for c in row_u) or any("REVLEV" in c for c in row_u):
                detected_cs12 = True
                start_row = idx + 1
                layout.code_col, layout.rev_col, layout.desc_col, layout.qty_col = 5, 7, 8, 10
                for c_i, cu in enumerate(row_u, start=1):
                    if "COMPONENT" in cu or cu in ("PART CODE", "PART NO", "ITEM ID"):
                        layout.code_col = c_i
                    elif "REVLEV" in cu or cu in ("REV", "REV R3", "REVISION"):
                        layout.rev_col = c_i
                    elif "OBJECT DESCRIPTION" in cu or cu in ("DESCRIPTION", "PART NAME"):
                        layout.desc_col = c_i
                    elif cu in ("QUANTITY", "QTY", "Q.TY", "SỐ LƯỢNG") and c_i <= 11:
                        layout.qty_col = c_i
                break

            if idx <= 2 and any(
                c in ("PART CODE", "MÃ LINH KIỆN", "COMPONENT", "ITEM ID", "PART NUMBER", "COMPONENT NUMBER")
                for c in row_u
            ):
                for c_i, cu in enumerate(row_u, start=1):
                    if cu in ("PART CODE", "MÃ LINH KIỆN", "COMPONENT", "ITEM ID", "PART NUMBER", "COMPONENT NUMBER"):
                        layout.code_col = c_i
                    elif "REV" in cu:
                        layout.rev_col = c_i
                    elif cu in ("DESCRIPTION", "OBJECT DESCRIPTION", "PART NAME", "TÊN LINH KIỆN"):
                        layout.desc_col = c_i
                    elif cu in ("QTY", "QUANTITY", "Q.TY", "SỐ LƯỢNG"):
                        layout.qty_col = c_i
                start_row = idx + 1
                break

        # SAP CS12 often has row 10 header and row 11 sub-header ("PART CODE" / blank row)
        if detected_cs12 and start_row == 11:
            row11 = next(ws_r3.iter_rows(min_row=11, max_row=11, max_col=layout.code_col + 2, values_only=True), ())
            c11 = normalize_part_code(_cell_at(row11, layout.code_col))
            if not c11 or c11 in ("COMPONENT NO.", "PART CODE"):
                start_row = 12
        layout.start_row = start_row

        r3_map: dict[str, R3PartRevInfo] = {}
        max_c = max(layout.code_col, layout.rev_col, layout.desc_col, layout.qty_col)
        empty_streak = 0
        last_row = start_row

        for r_idx, row in enumerate(ws_r3.iter_rows(min_row=start_row, max_col=max_c, values_only=True), start=start_row):
            code = normalize_part_code(_cell_at(row, layout.code_col))
            if not code or code.startswith("="):
                empty_streak += 1
                if empty_streak >= 300:
                    break
                continue
            empty_streak = 0
            last_row = r_idx

            rev = normalize_rev_value(_cell_at(row, layout.rev_col))
            desc = str(_cell_at(row, layout.desc_col) or "").strip()
            qty = _to_float(_cell_at(row, layout.qty_col), default=0.0)

            info = r3_map.get(code)
            if info is None:
                r3_map[code] = R3PartRevInfo(
                    part_code=code,
                    part_name=desc,
                    rev_r3=rev,
                    qty=qty,
                    row_count=1,
                    all_revs=[rev] if rev else [],
                )
            else:
                info.row_count += 1
                info.qty += qty
                if not info.part_name and desc:
                    info.part_name = desc
                if rev and rev not in info.all_revs:
                    info.all_revs.append(rev)
                if not info.rev_r3 and rev:
                    info.rev_r3 = rev
                info.multi_rev = len(info.all_revs) > 1

        layout.last_row = max(last_row, start_row)

        # Optional: collect CTTT members & CTTT sheet coordinates per part_code
        cttt_members: dict[str, list[str]] = defaultdict(list)
        cttt_name = next((s for s in wb.sheetnames if s.strip().upper() == "CTTT"), None)
        if cttt_name:
            ws_ct = wb[cttt_name]
            c_col, p_col, hdr_r = 3, 6, 2
            for r_i, row in enumerate(ws_ct.iter_rows(min_row=1, max_row=6, max_col=10, values_only=True), start=1):
                ru = [str(v or "").strip().upper() for v in row]
                if any("MÃ LINH KIỆN" in x or "PART CODE" in x for x in ru):
                    hdr_r = r_i
                    for ci, cu in enumerate(ru, start=1):
                        if "MÃ LINH KIỆN" in cu or "PART CODE" in cu or cu == "CODE":
                            c_col = ci
                        elif "PHỤ TRÁCH" in cu or cu in ("PIC", "MEMBER"):
                            p_col = ci
                    break
            layout.cttt_sheet_name = cttt_name
            layout.cttt_code_col = c_col
            layout.cttt_pic_col = p_col
            layout.cttt_start_row = hdr_r + 1
            cttt_last = layout.cttt_start_row

            empty_c = 0
            for r_i, row in enumerate(
                ws_ct.iter_rows(min_row=hdr_r + 1, max_col=max(c_col, p_col), values_only=True),
                start=hdr_r + 1,
            ):
                code = normalize_part_code(_cell_at(row, c_col))
                if not code or code.startswith("="):
                    empty_c += 1
                    if empty_c >= 200:
                        break
                    continue
                empty_c = 0
                cttt_last = r_i
                pic = str(_cell_at(row, p_col) or "").strip()
                if pic and pic not in cttt_members[code]:
                    cttt_members[code].append(pic)
            layout.cttt_last_row = max(cttt_last, layout.cttt_start_row)

        return r3_map, layout, dict(cttt_members)
    finally:
        wb.close()


# ---------------------------------------------------------------------------
# Comparison engine
# ---------------------------------------------------------------------------

_STATUS_SORT_ORDER = {
    "NG_REV_MISMATCH": 0,
    "NG_R3_REV_BLANK": 1,
    "ONLY_IN_REV_LIST": 2,
    "BLANK_DESIGN_REV": 3,
    "OK": 4,
    "ONLY_IN_R3": 5,
}


def _classify_rev_delta(design_rev: str, r3_rev: str, has_conflict: bool, r3_multi: bool) -> str:
    if design_rev.isdigit() and r3_rev.isdigit():
        d_i, r_i = int(design_rev), int(r3_rev)
        if r_i < d_i:
            return "r3_older"
        if r_i > d_i:
            return "r3_newer"
    if design_rev != r3_rev:
        return "alpha_diff"
    if has_conflict:
        return "conflict"
    if r3_multi:
        return "r3_multi_rev"
    return ""


def compare_r3_vs_rev_list(
    bom_path: str | Path,
    rev_list_path: str | Path,
    rev_mode: str = "main",
    filter_by_machine: bool = True,
    selected_sheets: list[str] | None = None,
    parsed_rev_list: ParsedRevList | None = None,
) -> RevCompareReport:
    """Compare SAP R3 Rev inside `bom_path` against Design Rev List."""
    bom_p = Path(bom_path)
    rev_p = Path(rev_list_path)
    mode = "pre" if str(rev_mode).lower() == "pre" else "main"

    parsed = parsed_rev_list or parse_rev_list_workbook(rev_p, selected_sheets=selected_sheets)
    r3_map, r3_layout, cttt_members = read_r3_revs_from_bom(bom_p)

    machine_code = extract_machine_code_from_bom_path(bom_p, r3_material=r3_layout.material_code)
    matched_col = match_machine_column(machine_code, parsed.metadata.machine_columns)

    use_machine_filter = bool(filter_by_machine and matched_col)
    scoped_items: list[RevListItem] = []
    for item in parsed.items_by_code.values():
        if use_machine_filter and matched_col is not None:
            if item.machine_qtys.get(matched_col, 0.0) <= 0:
                continue
        scoped_items.append(item)

    rows: list[RevCompareRow] = []
    seen_in_rev_list: set[str] = set()

    for item in scoped_items:
        seen_in_rev_list.add(item.part_code)
        eff_rev_pre = item.design_rev_pre
        eff_rev_main = item.design_rev_main
        if use_machine_filter and matched_col and matched_col in item.machine_revs:
            m_pre, m_main = item.machine_revs[matched_col]
            if m_pre or m_main:
                eff_rev_pre = m_pre
                eff_rev_main = m_main
        eff_pre_diff = bool(eff_rev_pre and eff_rev_main and eff_rev_pre != eff_rev_main)
        target_rev = (eff_rev_pre or eff_rev_main) if mode == "pre" else eff_rev_main
        r3_info = r3_map.get(item.part_code)
        mach_qty = item.machine_qtys.get(matched_col, None) if matched_col else None
        pics = ", ".join(cttt_members.get(item.part_code, []))

        if use_machine_filter and matched_col:
            eff_has_conflict = matched_col in item.machine_rev_conflicts
            eff_conflict_detail = item.machine_rev_conflicts.get(matched_col, "")
        else:
            eff_has_conflict = item.has_rev_conflict
            eff_conflict_detail = item.conflict_detail

        notes_parts = [item.notes] if item.notes else []
        if eff_has_conflict and eff_conflict_detail:
            notes_parts.append(f"[Rev conflict: {eff_conflict_detail}]")

        if r3_info is None:
            status = "ONLY_IN_REV_LIST"
            delta_kind = ""
            r3_rev = ""
            r3_qty = None
        else:
            r3_rev = r3_info.rev_r3
            r3_qty = r3_info.qty
            if r3_info.multi_rev:
                notes_parts.append(f"[R3 multi-Rev: {' / '.join(r3_info.all_revs)}]")

            has_conflicting_r3_rev = r3_info.multi_rev and any(
                rv != target_rev for rv in r3_info.all_revs
            )
            if not target_rev:
                status = "BLANK_DESIGN_REV"
                delta_kind = "r3_multi_rev" if r3_info.multi_rev else ""
            elif not r3_rev:
                status = "NG_R3_REV_BLANK"
                delta_kind = "r3_blank"
            elif has_conflicting_r3_rev:
                status = "NG_REV_MISMATCH"
                delta_kind = "r3_multi_rev"
            elif target_rev == r3_rev:
                status = "OK"
                delta_kind = "conflict" if eff_has_conflict else ("r3_multi_rev" if r3_info.multi_rev else "")
            else:
                status = "NG_REV_MISMATCH"
                delta_kind = _classify_rev_delta(target_rev, r3_rev, eff_has_conflict, r3_info.multi_rev)

        rows.append(
            RevCompareRow(
                part_code=item.part_code,
                part_name=item.part_name or (r3_info.part_name if r3_info else ""),
                source_sheet=item.source_sheet,
                unit=item.unit,
                design_rev_pre=eff_rev_pre,
                design_rev_main=eff_rev_main,
                target_design_rev=target_rev,
                pre_diff_main=eff_pre_diff,
                r3_rev=r3_rev,
                r3_qty=r3_qty,
                rev_list_machine_qty=mach_qty,
                status=status,
                delta_kind=delta_kind,
                checker=item.checker,
                cttt_members=pics,
                rework_flag=item.rework_flag,
                notes="; ".join(p for p in notes_parts if p),
                has_rev_conflict=eff_has_conflict,
            )
        )

    # Extra items present in SAP R3 (with qty > 0 or rev present) missing from scoped Rev List
    for code, r3_info in r3_map.items():
        if code in seen_in_rev_list:
            continue
        pics = ", ".join(cttt_members.get(code, []))
        rows.append(
            RevCompareRow(
                part_code=code,
                part_name=r3_info.part_name,
                source_sheet="R3",
                unit="R3_EXTRA",
                design_rev_pre="",
                design_rev_main="",
                target_design_rev="",
                pre_diff_main=False,
                r3_rev=r3_info.rev_r3,
                r3_qty=r3_info.qty,
                rev_list_machine_qty=None,
                status="ONLY_IN_R3",
                delta_kind="r3_multi_rev" if r3_info.multi_rev else "",
                checker="",
                cttt_members=pics,
                rework_flag="",
                notes=f"[R3 multi-Rev: {' / '.join(r3_info.all_revs)}]" if r3_info.multi_rev else "",
                has_rev_conflict=False,
            )
        )

    rows.sort(key=lambda r: (_STATUS_SORT_ORDER.get(r.status, 9), r.unit, r.part_code))

    rev_list_rows = [r for r in rows if r.status != "ONLY_IN_R3"]
    kpi = {
        "total_rev_list": len(rev_list_rows),
        "ok": sum(1 for r in rev_list_rows if r.status == "OK"),
        "ng": sum(1 for r in rev_list_rows if r.status in ("NG_REV_MISMATCH", "NG_R3_REV_BLANK")),
        "ng_mismatch": sum(1 for r in rev_list_rows if r.status == "NG_REV_MISMATCH"),
        "ng_r3_blank": sum(1 for r in rev_list_rows if r.status == "NG_R3_REV_BLANK"),
        "only_in_rev_list": sum(1 for r in rev_list_rows if r.status == "ONLY_IN_REV_LIST"),
        "blank_design_rev": sum(1 for r in rev_list_rows if r.status == "BLANK_DESIGN_REV"),
        "pre_diff_main": sum(1 for r in rev_list_rows if r.pre_diff_main),
        "only_in_r3": sum(1 for r in rows if r.status == "ONLY_IN_R3"),
    }

    return RevCompareReport(
        bom_path=bom_p,
        rev_list_path=rev_p,
        rev_mode=mode,
        machine_code=machine_code,
        matched_machine_col=matched_col,
        filter_by_machine=filter_by_machine,
        rev_list_meta=parsed.metadata,
        r3_layout=r3_layout,
        rows=rows,
        kpi=kpi,
    )


# ---------------------------------------------------------------------------
# Sheet injection (`Rev_List`) into BOM_*.xlsm
# ---------------------------------------------------------------------------

_REV_SHEET_HEADERS = [
    "STT",
    "Sheet Nguồn",
    "Unit",
    "Mã Linh Kiện (品番)",
    "Tên Linh Kiện (品名)",
    "SL Máy (Rev List)",
    "Rev Tiên Hành (先行組立)",
    "Rev Sản Xuất (本生産)",
    "Rev Yêu Cầu",
    "Rev R3 (Thực Tế)",
    "Kết Quả SS Rev",
    "Người Phụ Trách (CTTT)",
    "Khác Tiên Hành / Chính",
    "Xác Nhận TK (確認者)",
    "Ghi Chú (備考 / Rework)",
]


def _excel_sheet_ref(sheet_name: str) -> str:
    """Return an Excel formula sheet prefix, quoting names containing spaces/punctuation."""
    clean = str(sheet_name or "").strip()
    if re.fullmatch(r"[A-Za-z0-9_]+", clean):
        return clean
    return "'" + clean.replace("'", "''") + "'"


def _check_file_writable(path: Path) -> str | None:
    if not safe_exists(path):
        return f"File does not exist: {path}"
    try:
        with open(path, "r+b"):
            return None
    except PermissionError:
        return f"File is currently locked/opened by another program: {path.name}"
    except OSError as exc:
        return f"Cannot open file for writing ({path.name}): {exc}"


def _build_sheet_formula_rows(report: RevCompareReport) -> list[list[Any]]:
    """Build exact 15-column grid rows (starting at sheet Row 5) with live Excel formulas."""
    rev_items = [r for r in report.rows if r.status != "ONLY_IN_R3"]
    # Sort neatly by source_sheet, unit, part_code inside injected Excel sheet
    rev_items.sort(key=lambda r: (r.source_sheet, r.unit, r.part_code))

    r3_sheet = _excel_sheet_ref(report.r3_layout.sheet_name)
    code_letter = get_column_letter(report.r3_layout.code_col)
    rev_letter = get_column_letter(report.r3_layout.rev_col)
    r3_start = report.r3_layout.start_row
    r3_end = max(report.r3_layout.last_row + 500, 5000)
    code_rng = f"{r3_sheet}!${code_letter}${r3_start}:${code_letter}${r3_end}"
    rev_rng = f"{r3_sheet}!${rev_letter}${r3_start}:${rev_letter}${r3_end}"

    has_cttt = bool(report.r3_layout.cttt_sheet_name)
    if has_cttt:
        ct_ref = _excel_sheet_ref(report.r3_layout.cttt_sheet_name)
        ct_code_let = get_column_letter(report.r3_layout.cttt_code_col)
        ct_pic_let = get_column_letter(report.r3_layout.cttt_pic_col)
        ct_start = report.r3_layout.cttt_start_row
        ct_end = max(report.r3_layout.cttt_last_row + 500, 5000)
        ct_code_rng = f"{ct_ref}!${ct_code_let}${ct_start}:${ct_code_let}${ct_end}"
        ct_pic_rng = f"{ct_ref}!${ct_pic_let}${ct_start}:${ct_pic_let}${ct_end}"
    else:
        ct_code_rng = ""
        ct_pic_rng = ""

    grid: list[list[Any]] = []
    for idx, row_obj in enumerate(rev_items, start=1):
        xl_r = idx + 4  # data starts on row 5
        formula_req = (
            f'=IF(G{xl_r}<>"",G{xl_r},H{xl_r})'
            if report.rev_mode == "pre"
            else f"=H{xl_r}"
        )
        # Type-agnostic MATCH handles both text ('302XC...') and numeric-stored ('36222250') codes in R3/CTTT
        r3_match_expr = f"IFERROR(MATCH(D{xl_r},{code_rng},0),IFERROR(MATCH(VALUE(D{xl_r}),{code_rng},0),NA()))"
        formula_r3 = (
            f'=IF(ISNA({r3_match_expr}),"N/A",'
            f'IF(INDEX({rev_rng},{r3_match_expr})="","",'
            f'TEXT(INDEX({rev_rng},{r3_match_expr}),"00")))'
        )
        formula_cmp = (
            f'=IF(I{xl_r}="","Trống Rev TK",'
            f'IF(J{xl_r}="N/A","Thiếu trên R3",'
            f'IF(J{xl_r}="","NG (R3 trống Rev)",'
            f'IF(UPPER(TEXT(I{xl_r},"00"))=UPPER(TEXT(J{xl_r},"00")),"OK","NG (Lệch Rev)"))))'
        )
        if has_cttt:
            ct_match_expr = f"IFERROR(MATCH(D{xl_r},{ct_code_rng},0),IFERROR(MATCH(VALUE(D{xl_r}),{ct_code_rng},0),NA()))"
            formula_pic: Any = (
                f'=IFERROR(IF(INDEX({ct_pic_rng},{ct_match_expr})="","",'
                f'INDEX({ct_pic_rng},{ct_match_expr})),"")'
            )
        else:
            formula_pic = row_obj.cttt_members
        formula_pre_diff = f'=IF(OR(G{xl_r}="",H{xl_r}=""),"",IF(UPPER(TEXT(G{xl_r},"00"))<>UPPER(TEXT(H{xl_r},"00")),"Khác",""))'

        note_parts = []
        if row_obj.rework_flag:
            note_parts.append(f"Rework: {row_obj.rework_flag}")
        if row_obj.notes:
            note_parts.append(row_obj.notes)

        grid.append([
            idx,
            row_obj.source_sheet,
            row_obj.unit,
            row_obj.part_code,
            row_obj.part_name,
            float(row_obj.rev_list_machine_qty) if row_obj.rev_list_machine_qty is not None else "",
            row_obj.design_rev_pre,
            row_obj.design_rev_main,
            formula_req,
            formula_r3,
            formula_cmp,
            formula_pic,
            formula_pre_diff,
            row_obj.checker,
            " | ".join(note_parts),
        ])
    return grid


from src.core.excel_com import rgb_to_excel_bgr as _rgb_to_excel_bgr


def _populate_rev_sheet_via_excel_com(
    excel: Any,
    report: RevCompareReport,
    grid_rows: list[list[Any]],
) -> None:
    """Insert or replace `Rev_List` inside BOM workbook using fast bulk Excel COM writes."""
    wb_com = None
    try:
        wb_com = excel.Workbooks.Open(str(report.bom_path.resolve()), UpdateLinks=0, ReadOnly=False)

        # Replace existing sheet if present
        for ws_existing in list(wb_com.Worksheets):
            if str(ws_existing.Name).strip().upper() == REV_LIST_SHEET_NAME.upper():
                ws_existing.Delete()
                break

        # Place immediately after R3 sheet (or at end if R3 absent)
        after_ws = None
        for ws_cand in wb_com.Worksheets:
            if str(ws_cand.Name).strip().upper() == report.r3_layout.sheet_name.upper():
                after_ws = ws_cand
                break
        if after_ws is None:
            after_ws = wb_com.Worksheets(wb_com.Worksheets.Count)

        ws = wb_com.Worksheets.Add(After=after_ws)
        ws.Name = REV_LIST_SHEET_NAME

        mode_label = "先行組立 Rev (G)" if report.rev_mode == "pre" else "本生産 Rev (H)"
        ver_str = f"Ver {report.rev_list_meta.version}" if report.rev_list_meta.version else ""
        date_str = report.rev_list_meta.issued_date or ""
        mach_col_str = report.matched_machine_col or "Tất cả (không lọc mã)"

        ws.Range("A1").Value = (
            f"SO SÁNH DESIGN REV LIST ({report.rev_list_path.name} {ver_str} {date_str}) vs R3 REVLEV — Máy: {report.machine_code}"
        )
        ws.Range("A2").Value = f"Chuẩn chọn: {mode_label} | Cột mã máy: {mach_col_str}"

        last_row = max(5, 4 + len(grid_rows))
        ws.Range("C2").Value = "Tổng mã:"
        ws.Range("D2").Value = f"=COUNTA(D5:D{last_row})"
        ws.Range("E2").Value = "OK:"
        ws.Range("F2").Value = f'=COUNTIF(K5:K{last_row},"OK")'
        ws.Range("G2").Value = "NG Rev:"
        ws.Range("H2").Value = f'=COUNTIF(K5:K{last_row},"NG*")'
        ws.Range("I2").Value = "Thiếu R3:"
        ws.Range("J2").Value = f'=COUNTIF(K5:K{last_row},"Thiếu trên R3")'
        ws.Range("K2").Value = "Trống Rev TK:"
        ws.Range("L2").Value = f'=COUNTIF(K5:K{last_row},"Trống Rev TK")'
        ws.Range("C2:L2").Font.Bold = True

        ws.Range("A4:O4").Value = [tuple(_REV_SHEET_HEADERS)]
        if grid_rows:
            # Format literal text columns BEFORE writing values so leading zeros ('01') stay text.
            # Never apply '@' to formula columns (I, J, K, L, M) or Excel stores formulas as raw text.
            for col_let in ("D", "G", "H"):
                ws.Range(f"{col_let}5:{col_let}{last_row}").NumberFormat = "@"
            ws.Range(f"A5:O{last_row}").Value = [tuple(r) for r in grid_rows]

        # Styling & layout
        title_rng = ws.Range("A1:O1")
        title_rng.Merge()
        title_rng.Font.Bold = True
        title_rng.Font.Size = 12
        title_rng.Font.Color = 0xFFFFFF
        title_rng.Interior.Color = _rgb_to_excel_bgr("0F4B7A")

        hdr_rng = ws.Range("A4:O4")
        hdr_rng.Font.Bold = True
        hdr_rng.Font.Color = 0xFFFFFF
        hdr_rng.Interior.Color = _rgb_to_excel_bgr("1E3B55")
        hdr_rng.HorizontalAlignment = -4108
        hdr_rng.VerticalAlignment = -4108
        hdr_rng.WrapText = True
        hdr_rng.RowHeight = 30
        ws.Range("J4:L4").Interior.Color = _rgb_to_excel_bgr("15803D")

        # AutoFilter & Freeze Panes
        ws.Range(f"A4:O{last_row}").AutoFilter(Field=1)
        try:
            ws.Activate()
            excel.ActiveWindow.SplitRow = 4
            excel.ActiveWindow.FreezePanes = True
        except Exception:
            pass

        # Conditional formatting on Col K (`Kết Quả SS Rev`)
        cmp_rng = ws.Range(f"K5:K{last_row}")
        fc_ok = cmp_rng.FormatConditions.Add(Type=1, Operator=3, Formula1='="OK"')
        fc_ok.Interior.Color = _rgb_to_excel_bgr("DCFCE7")
        fc_ok.Font.Color = _rgb_to_excel_bgr("166534")
        fc_ok.Font.Bold = True

        fc_ng = cmp_rng.FormatConditions.Add(2, None, '=LEFT(K5,2)="NG"')
        fc_ng.Interior.Color = _rgb_to_excel_bgr("FEE2E2")
        fc_ng.Font.Color = _rgb_to_excel_bgr("991B1B")
        fc_ng.Font.Bold = True

        fc_miss = cmp_rng.FormatConditions.Add(Type=1, Operator=3, Formula1='="Thiếu trên R3"')
        fc_miss.Interior.Color = _rgb_to_excel_bgr("FEF3C7")
        fc_miss.Font.Color = _rgb_to_excel_bgr("92400E")
        fc_miss.Font.Bold = True

        widths = [7, 14, 18, 18, 32, 13, 14, 14, 13, 14, 19, 22, 14, 18, 36]
        for c_i, w in enumerate(widths, start=1):
            ws.Columns(c_i).ColumnWidth = w

        excel.CalculateFullRebuild()
        wb_com.Save()
    finally:
        if wb_com is not None:
            try:
                wb_com.Close(SaveChanges=False)
            except Exception:
                pass


def _populate_rev_sheet_via_openpyxl(
    report: RevCompareReport,
    grid_rows: list[list[Any]],
) -> None:
    """Fallback injector preserving VBA macros via `openpyxl(..., keep_vba=True)`."""
    is_vba = report.bom_path.suffix.lower() == ".xlsm"
    wb = openpyxl.load_workbook(str(report.bom_path), keep_vba=is_vba)
    try:
        for existing in list(wb.sheetnames):
            if existing.strip().upper() == REV_LIST_SHEET_NAME.upper():
                del wb[existing]
                break

        insert_idx = len(wb.sheetnames)
        for i, sname in enumerate(wb.sheetnames):
            if sname.strip().upper() == report.r3_layout.sheet_name.upper():
                insert_idx = i + 1
                break

        ws = wb.create_sheet(title=REV_LIST_SHEET_NAME, index=insert_idx)
        mode_label = "先行組立 Rev (G)" if report.rev_mode == "pre" else "本生産 Rev (H)"
        ver_str = f"Ver {report.rev_list_meta.version}" if report.rev_list_meta.version else ""
        date_str = report.rev_list_meta.issued_date or ""
        mach_col_str = report.matched_machine_col or "All (unfiltered)"

        ws.merge_cells("A1:O1")
        ws["A1"] = (
            f"SO SÁNH DESIGN REV LIST ({report.rev_list_path.name} {ver_str} {date_str}) "
            f"vs R3 REVLEV — Máy: {report.machine_code}"
        )
        ws["A1"].font = Font(name="Calibri", size=12, bold=True, color="FFFFFF")
        ws["A1"].fill = PatternFill("solid", fgColor="0F4B7A")
        ws["A1"].alignment = Alignment(horizontal="left", vertical="center")
        ws.row_dimensions[1].height = 24

        last_row = max(5, 4 + len(grid_rows))
        ws["A2"] = f"Chuẩn chọn: {mode_label} | Cột mã máy: {mach_col_str}"
        ws["C2"] = "Tổng mã:"
        ws["D2"] = f"=COUNTA(D5:D{last_row})"
        ws["E2"] = "OK:"
        ws["F2"] = f'=COUNTIF(K5:K{last_row},"OK")'
        ws["G2"] = "NG Rev:"
        ws["H2"] = f'=COUNTIF(K5:K{last_row},"NG*")'
        ws["I2"] = "Thiếu R3:"
        ws["J2"] = f'=COUNTIF(K5:K{last_row},"Thiếu trên R3")'
        ws["K2"] = "Trống Rev TK:"
        ws["L2"] = f'=COUNTIF(K5:K{last_row},"Trống Rev TK")'
        kpi_font = Font(name="Calibri", size=10, bold=True)
        for col_let in ("C", "D", "E", "F", "G", "H", "I", "J", "K", "L"):
            ws[f"{col_let}2"].font = kpi_font

        thin = Side(border_style="thin", color="CBD5E1")
        border_cell = Border(left=thin, right=thin, top=thin, bottom=thin)
        hdr_fill = PatternFill("solid", fgColor="1E3B55")
        pic_hdr_fill = PatternFill("solid", fgColor="15803D")
        hdr_font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")

        for c_i, title in enumerate(_REV_SHEET_HEADERS, start=1):
            cell = ws.cell(row=4, column=c_i, value=title)
            cell.font = hdr_font
            cell.fill = pic_hdr_fill if c_i in (10, 11, 12) else hdr_fill
            cell.border = border_cell
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.row_dimensions[4].height = 28

        center_cols = {1, 4, 7, 8, 9, 10, 11, 13}
        # Never apply '@' text format to formula columns (I=9, J=10) — parity with Excel COM path
        text_cols = {4, 7, 8}
        for r_offset, r_vals in enumerate(grid_rows, start=5):
            for c_i, val in enumerate(r_vals, start=1):
                cell = ws.cell(row=r_offset, column=c_i, value=val)
                cell.border = border_cell
                if c_i in text_cols:
                    cell.number_format = "@"
                if c_i in center_cols:
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                elif c_i == 6:
                    cell.alignment = Alignment(horizontal="right", vertical="center")
                else:
                    cell.alignment = Alignment(horizontal="left", vertical="center")

        ws.auto_filter.ref = f"A4:O{last_row}"
        ws.freeze_panes = "A5"

        # Conditional formatting for OK / NG / Missing on R3
        ok_fill = PatternFill("solid", fgColor="DCFCE7")
        ok_font = Font(color="166534", bold=True)
        ng_fill = PatternFill("solid", fgColor="FEE2E2")
        ng_font = Font(color="991B1B", bold=True)
        warn_fill = PatternFill("solid", fgColor="FEF3C7")
        warn_font = Font(color="92400E", bold=True)

        rng_str = f"K5:K{last_row}"
        ws.conditional_formatting.add(
            rng_str, CellIsRule(operator="equal", formula=['"OK"'], fill=ok_fill, font=ok_font)
        )
        ws.conditional_formatting.add(
            rng_str, FormulaRule(formula=['LEFT(K5,2)="NG"'], fill=ng_fill, font=ng_font)
        )
        ws.conditional_formatting.add(
            rng_str, CellIsRule(operator="equal", formula=['"Thiếu trên R3"'], fill=warn_fill, font=warn_font)
        )

        widths = [7, 14, 18, 18, 32, 13, 14, 14, 13, 14, 19, 22, 14, 18, 36]
        for c_i, w in enumerate(widths, start=1):
            ws.column_dimensions[get_column_letter(c_i)].width = w

        wb.save(str(report.bom_path))
        from src.reporting.excel_generator import ensure_valid_xlsm_file

        ensure_valid_xlsm_file(report.bom_path)
    finally:
        wb.close()


def inject_rev_list_sheet_into_bom(
    bom_path: str | Path,
    rev_list_path: str | Path,
    rev_mode: str = "main",
    filter_by_machine: bool = True,
    selected_sheets: list[str] | None = None,
    parsed_rev_list: ParsedRevList | None = None,
    com_session: Any | None = None,
) -> RevSheetInjectResult:
    """Create/update sheet `Rev_List` inside `BOM_*.xlsm` with live R3 lookup & comparison formulas."""
    bom_p = Path(bom_path)
    lock_err = _check_file_writable(bom_p)
    if lock_err:
        return RevSheetInjectResult(bom_path=bom_p, error=lock_err)

    report = compare_r3_vs_rev_list(
        bom_path=bom_p,
        rev_list_path=rev_list_path,
        rev_mode=rev_mode,
        filter_by_machine=filter_by_machine,
        selected_sheets=selected_sheets,
        parsed_rev_list=parsed_rev_list,
    )
    grid_rows = _build_sheet_formula_rows(report)

    used_com = False
    if com_session is not None and getattr(com_session, "excel", None) is not None:
        try:
            _populate_rev_sheet_via_excel_com(com_session.excel, report, grid_rows)
            used_com = True
        except Exception as exc:
            logger.warning("Excel COM Rev_List injection failed for %s (%s); falling back to openpyxl.", bom_p.name, exc)
    else:
        from src.reporting.form_ssbom_builder import FormSsbomBatchSession

        with FormSsbomBatchSession() as own_session:
            if own_session.excel is not None:
                try:
                    _populate_rev_sheet_via_excel_com(own_session.excel, report, grid_rows)
                    used_com = True
                except Exception as exc:
                    logger.warning(
                        "Excel COM Rev_List injection failed for %s (%s); falling back to openpyxl.",
                        bom_p.name,
                        exc,
                    )

    if not used_com:
        _populate_rev_sheet_via_openpyxl(report, grid_rows)

    return RevSheetInjectResult(
        bom_path=bom_p,
        sheet_name=REV_LIST_SHEET_NAME,
        rows_written=len(grid_rows),
        ok_count=report.kpi.get("ok", 0),
        ng_count=report.kpi.get("ng", 0),
        only_rev_list_count=report.kpi.get("only_in_rev_list", 0),
        matched_machine_col=report.matched_machine_col,
        used_excel_com=used_com,
    )


def inject_rev_list_batch(
    bom_paths: list[Path | str],
    rev_list_path: str | Path,
    rev_mode: str = "main",
    filter_by_machine: bool = True,
    selected_sheets: list[str] | None = None,
    progress_callback: Any | None = None,
) -> list[RevSheetInjectResult]:
    """Batch-inject `Rev_List` into multiple BOM_*.xlsm files reusing one parsed Rev List & COM session."""
    from src.reporting.form_ssbom_builder import FormSsbomBatchSession

    parsed = parse_rev_list_workbook(rev_list_path, selected_sheets=selected_sheets)
    results: list[RevSheetInjectResult] = []
    total = len(bom_paths)

    with FormSsbomBatchSession() as session:
        for idx, p in enumerate(bom_paths, start=1):
            bom_p = Path(p)
            if progress_callback:
                progress_callback(idx, total, bom_p.name)
            try:
                res = inject_rev_list_sheet_into_bom(
                    bom_path=bom_p,
                    rev_list_path=rev_list_path,
                    rev_mode=rev_mode,
                    filter_by_machine=filter_by_machine,
                    selected_sheets=selected_sheets,
                    parsed_rev_list=parsed,
                    com_session=session,
                )
            except Exception as exc:
                res = RevSheetInjectResult(bom_path=bom_p, error=str(exc))
            results.append(res)

    return results


# ---------------------------------------------------------------------------
# Standalone 2-sheet Excel summary export (non-invasive)
# ---------------------------------------------------------------------------


def export_rev_compare_to_excel(
    report: RevCompareReport,
    out_path: str | Path,
    rows_to_export: list[RevCompareRow] | None = None,
) -> Path:
    """Export standalone 2-sheet comparison workbook without modifying original BOM file."""
    target = Path(out_path)
    target.parent.mkdir(parents=True, exist_ok=True)
    export_rows = rows_to_export if rows_to_export is not None else report.rows

    wb = openpyxl.Workbook()
    ws_sum = wb.active
    ws_sum.title = "Tong_Hop_Unit_Rev"
    ws_sum.append(["Model", report.machine_code, "Rev Mode", report.rev_mode, "Machine Col", report.matched_machine_col or "-"])
    ws_sum.append(["Unit", "Tổng LK", "Khớp OK", "NG Lệch Rev", "NG R3 Trống", "Thiếu trên R3", "Chỉ có ở R3", "Khác Tiên Hành / Chính"])

    by_unit: dict[str, list[RevCompareRow]] = defaultdict(list)
    for r in export_rows:
        by_unit[r.unit or "-"].append(r)

    for unit_name in sorted(by_unit.keys()):
        u_rows = by_unit[unit_name]
        ws_sum.append([
            unit_name,
            len(u_rows),
            sum(1 for x in u_rows if x.status == "OK"),
            sum(1 for x in u_rows if x.status == "NG_REV_MISMATCH"),
            sum(1 for x in u_rows if x.status == "NG_R3_REV_BLANK"),
            sum(1 for x in u_rows if x.status == "ONLY_IN_REV_LIST"),
            sum(1 for x in u_rows if x.status == "ONLY_IN_R3"),
            sum(1 for x in u_rows if x.pre_diff_main),
        ])

    ws_det = wb.create_sheet("Chi_Tiet_So_Sanh_Rev")
    ws_det.append([
        "Mã Linh Kiện",
        "Tên Linh Kiện",
        "Unit",
        "Sheet Nguồn",
        "Rev Tiên Hành",
        "Rev Sản Xuất",
        "Rev Yêu Cầu",
        "Rev R3",
        "Trạng Thái",
        "SL Máy (Rev List)",
        "SL R3",
        "Xác Nhận TK",
        "Phụ Trách (CTTT)",
        "Ghi Chú",
    ])
    for r in export_rows:
        ws_det.append([
            r.part_code,
            r.part_name,
            r.unit,
            r.source_sheet,
            r.design_rev_pre,
            r.design_rev_main,
            r.target_design_rev,
            r.r3_rev,
            r.status,
            r.rev_list_machine_qty,
            r.r3_qty,
            r.checker,
            r.cttt_members,
            r.notes,
        ])

    wb.save(str(target))
    wb.close()
    return target
