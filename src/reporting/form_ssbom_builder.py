"""PE Standard form_ssbom.xlsm Master BOM Builder.

Populates the official KDTVN PE macro-enabled template (`form_ssbom.xlsm`)
to produce `BOM_<MachineCode>.xlsm` with 100% formula, VBA macro, and PivotTable
parity with `md_TaoFileSSB.bas` and `tonghopdl.bas` (e.g. `BOM_110C1B3LV0.xlsm`).

Supports:
1. Primary Windows Excel COM engine (`FormSsbomBatchSession` reusing a single
   isolated `DispatchEx("Excel.Application")` across batch runs).
2. Deterministic `openpyxl(..., keep_vba=True)` fallback when Excel COM is
   disabled (`SSBOM_DISABLE_EXCEL_COM=1`) or unavailable in CI/test environments.
"""

from __future__ import annotations

import datetime
import logging
import os
import re
import shutil
import sys
import threading
import zipfile
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Sequence

import openpyxl
import pandas as pd

from src.core.path_utils import (
    get_app_base_dir,
    is_unc_path_accessible,
    normalize_cross_factory_unc_path,
    safe_exists,
    safe_is_file,
)
from src.reporting.excel_generator import ensure_valid_xlsm_file

logger = logging.getLogger(__name__)

DEFAULT_UNC_FORM_SSBOM_PATH = (
    r"\\fstvn01.kdtvn.local\Data\00_KDTVN Common(KDTVN共通)\⑤Production Engineering(製造技術)"
    r"\Hang muc can luu\Vinh\Pm_sosanhBOM\form_ssbom.xlsm"
)

# Excel COM constants
_MSO_AUTOMATION_SECURITY_FORCE_DISABLE = 3
_XL_UP = -4162
_XL_TO_LEFT = -4159
_XL_TO_RIGHT = -4161
_XL_ROW_FIELD = 1
_XL_HIDDEN = 0
_XL_COUNT = -4112
_XL_SUM = -4157
_XL_DATABASE = 1
_XL_WHOLE = 1
_XL_DELIMITED = 1
_XL_DOUBLE_QUOTE = 1

_MSI_EDITABLE_COLS = (1, 2, 4, 5, 6, 7, 8, 9, 10, 12)  # A, B, D, E, F, G, H, I, J, L
_NUMERIC_STR_RE = re.compile(r"^[+-]?\d+(?:\.\d+)?$")


@dataclass
class MemberConsolidatedPayload:
    """Consolidated member workbook data for a single machine."""

    machine_code: str
    cttt_rows: list[dict[str, Any]] = field(default_factory=list)
    msi_slots: dict[int, dict[int, Any]] = field(default_factory=dict)
    label_7980_rows: list[tuple[Any, ...]] = field(default_factory=list)
    label_7990_rows: list[tuple[Any, ...]] = field(default_factory=list)
    member_files: list[Path] = field(default_factory=list)


def coerce_excel_general_value(val: Any) -> Any:
    """Mimic Excel TextToColumns General conversion without corrupting scientific-like part codes."""
    if val is None:
        return None
    if isinstance(val, bool):
        return val
    if isinstance(val, int):
        return val
    if isinstance(val, float):
        try:
            if pd.isna(val):
                return None
        except Exception:
            pass
        return int(val) if val.is_integer() else val

    s = str(val).strip()
    if not s:
        return None
    if _NUMERIC_STR_RE.match(s):
        digits_only = s.lstrip("+-").replace(".", "")
        if len(digits_only) <= 15:
            try:
                num = float(s)
                return int(num) if num.is_integer() else num
            except (ValueError, OverflowError):
                return s
    return s


def resolve_form_ssbom_template(
    custom_path: Path | str | None = None,
    base_dir: Path | str | None = None,
) -> Path:
    """Resolve `form_ssbom.xlsm` path with priority: custom -> UNC -> bundled local copy."""
    candidates_unc_or_custom: list[str] = []
    if custom_path is not None and str(custom_path).strip():
        candidates_unc_or_custom.append(str(custom_path).strip())

    candidates_unc_or_custom.append(DEFAULT_UNC_FORM_SSBOM_PATH)
    norm_unc = normalize_cross_factory_unc_path(DEFAULT_UNC_FORM_SSBOM_PATH)
    if norm_unc and norm_unc not in candidates_unc_or_custom:
        candidates_unc_or_custom.append(norm_unc)

    for raw_cand in candidates_unc_or_custom:
        p_norm = raw_cand.replace("/", "\\")
        if p_norm.startswith("\\\\"):
            if not is_unc_path_accessible(p_norm, timeout=0.35):
                continue
        if safe_is_file(raw_cand):
            return Path(raw_cand)

    local_candidates: list[Path] = []
    if getattr(sys, "frozen", False):
        if hasattr(sys, "_MEIPASS"):
            local_candidates.append(Path(getattr(sys, "_MEIPASS")) / "form_ssbom.xlsm")
        exe_dir = Path(sys.executable).resolve().parent
        local_candidates.append(exe_dir / "_internal" / "form_ssbom.xlsm")
        local_candidates.append(exe_dir / "form_ssbom.xlsm")

    if base_dir is not None and safe_exists(base_dir):
        local_candidates.append(Path(base_dir) / "form_ssbom.xlsm")

    app_base = get_app_base_dir()
    local_candidates.append(app_base / "form_ssbom.xlsm")
    local_candidates.append(Path(__file__).resolve().parents[2] / "form_ssbom.xlsm")

    for cand in local_candidates:
        if safe_is_file(cand):
            return cand.resolve()

    raise FileNotFoundError(
        "Could not locate template 'form_ssbom.xlsm' on LAN or in bundled application assets."
    )


def _is_member_workbook_file(f_path: Path) -> bool:
    if not f_path.is_file():
        return False
    name = f_path.name
    if name.startswith("~$"):
        return False
    ext = f_path.suffix.lower()
    if ext not in (".xlsm", ".xlsx", ".xls"):
        return False
    upper = name.upper()
    if upper.startswith(("BOM_", "BOM ", "PLM", "R3", "TONGHOP")):
        return False
    if any(tok in upper for tok in ("TONGHOP", "FORM_SSBOM")):
        return False
    return True


def collect_machine_member_payload(
    machine_code: str,
    machine_dir: Path,
    staff_roster: list[Any] | None = None,
    fallback_cttt: list[dict[str, Any]] | None = None,
    fallback_msi: list[dict[str, Any]] | None = None,
    fallback_labels: list[dict[str, Any]] | None = None,
) -> MemberConsolidatedPayload:
    """Merge member workbooks from `<machine_dir>/phutrach/` and `<machine_dir>/` (preferring `<machine_dir>/`)."""
    payload = MemberConsolidatedPayload(machine_code=machine_code)

    files_by_stem: dict[str, Path] = {}
    phutrach_dir = machine_dir / "phutrach"
    if safe_exists(phutrach_dir) and phutrach_dir.is_dir():
        for f in sorted(phutrach_dir.glob("*.xls*"), key=lambda p: p.name.lower()):
            if _is_member_workbook_file(f):
                files_by_stem[f.stem.lower()] = f

    if safe_exists(machine_dir) and machine_dir.is_dir():
        for f in sorted(machine_dir.glob("*.xls*"), key=lambda p: p.name.lower()):
            if _is_member_workbook_file(f):
                files_by_stem[f.stem.lower()] = f

    roster_subunit_map: dict[str, str] = {}
    if staff_roster:
        for item in staff_roster:
            eng = str(getattr(item, "engineer_name", "") or "").strip()
            sub_u = str(getattr(item, "sub_unit", "") or "").strip()
            if eng:
                roster_subunit_map[eng.lower()] = sub_u or "HONTAI"

    member_files = [files_by_stem[k] for k in sorted(files_by_stem.keys())]
    payload.member_files = member_files

    def _at(row_vals: tuple[Any, ...], col_1based: int) -> Any:
        return row_vals[col_1based - 1] if len(row_vals) >= col_1based else None

    for f_path in member_files:
        eng_name = f_path.stem
        default_sub = roster_subunit_map.get(eng_name.lower(), "HONTAI")
        try:
            wb = openpyxl.load_workbook(f_path, data_only=True, read_only=True)
            try:
                ws_cttt = (
                    wb["CTTT"]
                    if "CTTT" in wb.sheetnames
                    else (wb.worksheets[0] if wb.worksheets else None)
                )
                if ws_cttt is not None:
                    for row in ws_cttt.iter_rows(min_row=3, max_col=16, values_only=True):
                        raw_code = _at(row, 3)
                        p_code = str(raw_code or "").strip().upper()
                        if not p_code or p_code in (
                            "NONE",
                            "MÃ LINH KIỆN",
                            "MÃ LK",
                            "PART NUMBER",
                            "PARTS NO",
                        ):
                            continue
                        raw_sub = str(_at(row, 1) or "").strip()
                        sub_val = raw_sub if raw_sub and raw_sub.upper() != "NONE" else default_sub
                        page_val = _at(row, 2)
                        page_str = str(page_val).strip() if page_val is not None and str(page_val).strip() else "01"
                        part_name = str(_at(row, 4) or "").strip()
                        raw_qty = _at(row, 5)
                        qty_val: float | int = 1.0
                        try:
                            if raw_qty is not None and str(raw_qty).strip() != "":
                                qty_f = float(raw_qty)
                                qty_val = int(qty_f) if qty_f.is_integer() else qty_f
                        except (ValueError, TypeError):
                            if not part_name:
                                part_name = str(raw_qty or "").strip()
                            try:
                                alt_q = _at(row, 7)
                                if alt_q is not None and str(alt_q).strip() != "":
                                    qty_f = float(alt_q)
                                    qty_val = int(qty_f) if qty_f.is_integer() else qty_f
                            except (ValueError, TypeError):
                                qty_val = 1

                        explain_val = _at(row, 15)
                        explain_str = (
                            str(explain_val).strip()
                            if explain_val is not None and str(explain_val).strip().upper() != "NONE"
                            else ""
                        )
                        payload.cttt_rows.append(
                            {
                                "machine_code": machine_code,
                                "SUB": sub_val,
                                "TRANG CTTT": page_str,
                                "MÃ LINH KIỆN": p_code,
                                "TÊN LINH KIỆN": part_name,
                                "SỐ LƯỢNG": qty_val,
                                "PHỤ TRÁCH": eng_name,
                                "Giải thích": explain_str,
                            }
                        )

                if "MSI" in wb.sheetnames:
                    ws_msi = wb["MSI"]
                    for r_idx, row in enumerate(
                        ws_msi.iter_rows(min_row=2, max_row=36, max_col=12, values_only=True),
                        start=2,
                    ):
                        slot = payload.msi_slots.get(r_idx)
                        for c_idx in _MSI_EDITABLE_COLS:
                            v = _at(row, c_idx)
                            if v is not None and str(v).strip() != "":
                                if slot is None:
                                    slot = {}
                                    payload.msi_slots[r_idx] = slot
                                slot[c_idx] = v

                if "Label_7980_7990" in wb.sheetnames:
                    ws_lbl = wb["Label_7980_7990"]
                    for row in ws_lbl.iter_rows(min_row=2, max_col=12, values_only=True):
                        row_7980 = tuple(_at(row, c) for c in range(1, 7))
                        if any(
                            v is not None and str(v).strip() != ""
                            for v in (row_7980[0], row_7980[2], row_7980[3])
                        ):
                            pic_7980 = row_7980[5] if row_7980[5] not in (None, "") else eng_name
                            payload.label_7980_rows.append((*row_7980[:5], pic_7980))

                        row_7990 = tuple(_at(row, c) for c in range(7, 13))
                        if any(
                            v is not None and str(v).strip() != ""
                            for v in (row_7990[0], row_7990[2], row_7990[3])
                        ):
                            pic_7990 = row_7990[5] if row_7990[5] not in (None, "") else eng_name
                            payload.label_7990_rows.append((*row_7990[:5], pic_7990))
            finally:
                wb.close()
        except Exception as exc:
            logger.warning("Could not read member workbook %s: %s", f_path, exc)

    # Session-state fallbacks when no member workbooks exist on disk yet
    if not payload.cttt_rows and fallback_cttt:
        payload.cttt_rows = [
            dict(r)
            for r in fallback_cttt
            if not r.get("machine_code") or r.get("machine_code") == machine_code
        ]
    if not payload.msi_slots and fallback_msi:
        slot_r = 2
        for r in fallback_msi:
            if r.get("machine_code") and r.get("machine_code") != machine_code:
                continue
            if slot_r > 36:
                break
            payload.msi_slots[slot_r] = {
                col: val
                for col, val in ((1, r.get("A")), (2, r.get("B")), (4, r.get("D")), (5, r.get("E")))
                if val is not None and str(val).strip() != ""
            }
            slot_r += 1
    if not payload.label_7980_rows and fallback_labels:
        for r in fallback_labels:
            if r.get("machine_code") and r.get("machine_code") != machine_code:
                continue
            if r.get("C"):
                payload.label_7980_rows.append(
                    ("", "", r.get("C"), "", 1, r.get("PHUTRACH", ""))
                )

    return payload


def parse_raw_plm_to_13cols(plm_path: Path | None) -> list[list[Any]]:
    """Parse raw PLM workbook into 13-column rows (`A..M` of `form_ssbom.xlsm` sheet `PLM`).

    Handles:
    - 14-column Teamcenter export (`A='Home'`, `B='Level'`, ..., `N='Item Rev Status'`)
    - 13-column export (`A='Level'`, ..., `M='Item Rev Status'`)
    - Generic DataFrame `.xlsx` (`level`, `item_id`, `item_name`, `quantity`, `revision`)
    - Non-Excel stub files (returns `[]` safely without crashing).
    """
    if plm_path is None or not safe_is_file(plm_path):
        return []

    try:
        if not zipfile.is_zipfile(plm_path):
            logger.warning("PLM file %s is not a valid .xlsx archive; treating as empty.", plm_path)
            return []
        wb = openpyxl.load_workbook(plm_path, data_only=True, read_only=True)
    except Exception as exc:
        logger.warning("Could not open PLM file %s (%s); treating as empty.", plm_path, exc)
        return []

    try:
        if not wb.worksheets:
            return []
        ws = wb.worksheets[0]
        if hasattr(ws, "reset_dimensions"):
            ws.reset_dimensions()
        raw_rows = [list(r) for r in ws.iter_rows(min_row=1, values_only=True)]
        if len(raw_rows) <= 1:
            return []

        from src.core.tc24_roundtrip import count_level_header_columns, filter_tc24_removed_rows

        raw_rows, cm0_res = filter_tc24_removed_rows(plm_path, raw_rows)
        if cm0_res.removed_excel_rows:
            logger.info(
                "Filtered %d Cm0RemovedLine rows from %s (mode=%s)",
                len(cm0_res.removed_excel_rows),
                plm_path.name,
                cm0_res.match_mode,
            )
        if len(raw_rows) <= 1:
            return []

        hdr = [str(v or "").strip() for v in raw_rows[0]]
        hdr_low = [h.lower() for h in hdr]

        out: list[list[Any]] = []
        if len(hdr_low) >= 2 and hdr_low[0] == "home" and "level" in hdr_low[1]:
            # Standard 14-column Teamcenter export -> slice B..N (indices 1..13)
            for r in raw_rows[1:]:
                sliced = list(r[1:14]) + [None] * max(0, 13 - len(r[1:14]))
                if not any(v is not None and str(v).strip() != "" for v in sliced[:5]):
                    continue
                sliced[0] = coerce_excel_general_value(sliced[0])
                sliced[2] = coerce_excel_general_value(sliced[2])
                sliced[4] = coerce_excel_general_value(sliced[4])
                sliced[11] = coerce_excel_general_value(sliced[11])
                out.append(sliced[:13])
            return out

        has_canonical_13_prefix = (
            len(hdr_low) >= 13
            and hdr_low[:3] == ["level", "item type", "item id"]
        )
        non_empty_hdr_count = sum(1 for h in hdr_low if h)
        level_hdr_count = count_level_header_columns(raw_rows[0])
        is_raw_tc24 = not has_canonical_13_prefix and (
            non_empty_hdr_count >= 20
            or level_hdr_count >= 2
            or "parts text" in hdr_low
            or "revision name" in hdr_low
        )
        if is_raw_tc24:
            from src.automation.tc2412.standardizer import transform_24_to_14_columns

            cleaned_raw = [raw_rows[0]] + [
                r for r in raw_rows[1:]
                if any(v is not None and str(v).strip() != "" for v in r)
            ]
            if len(cleaned_raw) <= 1:
                return []
            rows_14 = transform_24_to_14_columns(cleaned_raw, prune_electrical=False)
            for r in rows_14[1:]:
                sliced = list(r[1:14]) + [None] * max(0, 13 - len(r[1:14]))
                if not any(v is not None and str(v).strip() != "" for v in sliced[:5]):
                    continue
                sliced[0] = coerce_excel_general_value(sliced[0])
                sliced[2] = coerce_excel_general_value(sliced[2])
                sliced[4] = coerce_excel_general_value(sliced[4])
                sliced[11] = coerce_excel_general_value(sliced[11])
                out.append(sliced[:13])
            return out

        if hdr_low and "level" in hdr_low[0] and len(hdr_low) >= 10:
            # Already 13-column layout A..M
            for r in raw_rows[1:]:
                sliced = list(r[:13]) + [None] * max(0, 13 - len(r[:13]))
                if not any(v is not None and str(v).strip() != "" for v in sliced[:5]):
                    continue
                sliced[0] = coerce_excel_general_value(sliced[0])
                sliced[2] = coerce_excel_general_value(sliced[2])
                sliced[4] = coerce_excel_general_value(sliced[4])
                sliced[11] = coerce_excel_general_value(sliced[11])
                out.append(sliced[:13])
            return out

        # Generic column-name mapping (e.g. DataFrame export) — preserve first column on duplicates
        col_idx: dict[str, int] = {}
        for i, name in enumerate(hdr_low):
            if name and name not in col_idx:
                col_idx[name] = i

        def _pick(row_t: Sequence[Any], *names: str, default: Any = None) -> Any:
            for n in names:
                if n in col_idx and col_idx[n] < len(row_t):
                    v = row_t[col_idx[n]]
                    if v is not None and str(v).strip() != "":
                        return v
            return default

        for r in raw_rows[1:]:
            code = _pick(r, "item id", "item_id", "part_code", "part code", "material")
            if code is None:
                continue
            lvl = _pick(r, "level", default=1)
            qty = _pick(r, "quantity", "qty", default=1)
            name = _pick(r, "item name", "item_name", "parts text", "description", default="")
            rev = _pick(r, "item rev", "revision", "rev", default="")
            row13: list[Any] = [
                coerce_excel_general_value(lvl),
                _pick(r, "item type", "item_type", default="Part"),
                coerce_excel_general_value(code),
                _pick(r, "has children", "has_children", default="False"),
                coerce_excel_general_value(qty),
                _pick(r, "1st parts", "first_parts"),
                _pick(r, "2nd bom flag", "second_bom_flag"),
                _pick(r, "occurrence effectivities", "effectivity"),
                _pick(r, "item revision projects list", "project_list"),
                name,
                _pick(r, "notice no", "notice_no"),
                coerce_excel_general_value(rev),
                _pick(r, "item rev status", "item_rev_status"),
            ]
            out.append(row13)
        return out
    finally:
        wb.close()


def parse_raw_r3_to_cs12_17cols(r3_path: Path | None) -> list[list[Any]]:
    """Parse raw SAP R3 file (`.xls` UTF-16/UTF-8 TSV or `.xlsx`) into 17-column CS12 layout (`A1:Q<lr>`).

    Applies exact VBA `md_TaoFileSSB` / `capnhat_R3` alignment:
    - Searches Col F (`index 5`) for exact `'RevLev'`:
      - If NOT found: deletes Col H (`index 7`) -> shifts `I..R` left into `H..Q`.
      - If found (Virgo): inserts empty Col F (`index 5`) then deletes Col H (`index 7`).
    - If input is a simple tabular DataFrame `.xlsx` (header on Row 1), places headers on Row 10
      and data starting on Row 12 (`E=Component`, `G=RevLev`, `H=Description`, `J=Quantity`)
      so `R3!T12:U2520` and `CTTT!M3` formulas work identically!
    """
    if r3_path is None or not safe_is_file(r3_path):
        return []

    raw_grid: list[list[Any]] = []
    if zipfile.is_zipfile(r3_path):
        try:
            wb = openpyxl.load_workbook(r3_path, data_only=True, read_only=True)
            try:
                if wb.worksheets:
                    ws = wb.worksheets[0]
                    for r in ws.iter_rows(min_row=1, max_col=20, values_only=True):
                        raw_grid.append(list(r))
            finally:
                wb.close()
        except Exception as exc:
            logger.warning("Could not read R3 .xlsx %s: %s", r3_path, exc)
            return []
    else:
        try:
            raw_bytes = r3_path.read_bytes()
        except Exception as exc:
            logger.warning("Could not read R3 file %s: %s", r3_path, exc)
            return []

        if len(raw_bytes) < 16 or b"\t" not in raw_bytes and b"\x09\x00" not in raw_bytes:
            logger.warning("R3 file %s is not a TSV/CS12 export; treating as empty.", r3_path)
            return []

        text_content = ""
        for enc in ("utf-16", "utf-16-le", "utf-8-sig", "cp1252", "latin-1"):
            try:
                decoded = raw_bytes.decode(enc)
                if "\t" in decoded:
                    text_content = decoded
                    break
            except Exception:
                continue

        if not text_content:
            return []

        for line in text_content.splitlines():
            raw_grid.append([cell.strip() for cell in line.split("\t")])

    if not raw_grid:
        return []

    # Detect whether this is a CS12 report (has >= 10 rows or 'Dynamic List Display' / 'Component' in col E)
    is_cs12 = False
    for r in raw_grid[:12]:
        joined = " ".join(str(x or "") for x in r)
        if "Dynamic List Display" in joined or "Explosion level" in joined or "Component number" in joined:
            is_cs12 = True
            break

    if is_cs12:
        has_revlev_in_col_f = any(
            len(r) >= 6 and str(r[5] or "").strip() == "RevLev" for r in raw_grid
        )
        aligned: list[list[Any]] = []
        for idx, r in enumerate(raw_grid):
            row_ext = list(r) + [None] * max(0, 20 - len(r))
            if has_revlev_in_col_f:
                row_ext.insert(5, None)
            # Delete col H (0-based index 7)
            del row_ext[7]
            row_17 = row_ext[:17]
            if idx >= 11:
                row_17[4] = coerce_excel_general_value(row_17[4])
                row_17[6] = coerce_excel_general_value(row_17[6])
                # Handle thousand separators like '1,000' or '1.000' in SAP quantities
                q_raw = row_17[9]
                if isinstance(q_raw, str):
                    q_clean = q_raw.strip().replace(",", "")
                    row_17[9] = coerce_excel_general_value(q_clean)
                else:
                    row_17[9] = coerce_excel_general_value(q_raw)
            aligned.append(row_17)
        return aligned

    # Tabular DataFrame R3 .xlsx fallback -> map onto CS12 rows 10 (header) & 12+ (data)
    hdr_low = [str(x or "").strip().lower() for x in raw_grid[0]]
    col_map = {h: i for i, h in enumerate(hdr_low)}

    def _pick_r3(row_l: list[Any], *names: str, default: Any = None) -> Any:
        for n in names:
            if n in col_map and col_map[n] < len(row_l):
                val = row_l[col_map[n]]
                if val is not None and str(val).strip() != "":
                    return val
        return default

    cs12_rows: list[list[Any]] = [[None] * 17 for _ in range(11)]
    cs12_rows[0][0] = "Dynamic List Display"
    cs12_rows[9] = [
        None,
        "Explosion level",
        "Item Number",
        "Item cat.",
        "Component number",
        "Asm",
        "RevLev",
        "Object description",
        "Bulk Mat.",
        "Quantity",
        "Un",
        *([None] * 6),
    ]
    for r in raw_grid[1:]:
        comp = _pick_r3(r, "material", "component (material)", "component", "component number", "part_code")
        if comp is None:
            continue
        lvl = _pick_r3(r, "level", "explosion level", default=1)
        desc = _pick_r3(r, "description", "object description", "part_name", default="")
        qty = _pick_r3(r, "quantity", "component quantity", "qty", default=0)
        uom = _pick_r3(r, "uom", "unit of measure", "un", default="PC")
        rev = _pick_r3(r, "revision", "revision level (revlev)", "revlev", "rev_r3", default="")
        row17 = [None] * 17
        row17[1] = lvl
        row17[4] = coerce_excel_general_value(comp)
        row17[6] = coerce_excel_general_value(rev)
        row17[7] = desc
        row17[9] = coerce_excel_general_value(qty)
        row17[10] = uom
        cs12_rows.append(row17)
    return cs12_rows


class FormSsbomBatchSession:
    """Context manager reusing a single isolated Excel.Application across batch BOM builds."""

    def __init__(self, use_excel_com: bool | None = None) -> None:
        if use_excel_com is None:
            if "PYTEST_CURRENT_TEST" in os.environ and os.environ.get("SSBOM_FORCE_REAL_EXCEL_COM") != "1":
                use_excel_com = False
            else:
                use_excel_com = os.environ.get("SSBOM_DISABLE_EXCEL_COM") != "1"
        self.use_excel_com = use_excel_com
        self.excel: Any = None
        self._co_initialized = False

    def __enter__(self) -> FormSsbomBatchSession:
        if not self.use_excel_com:
            return self
        try:
            import pythoncom
            import win32com.client

            if threading.current_thread() is not threading.main_thread():
                pythoncom.CoInitialize()
                self._co_initialized = True
            else:
                try:
                    pythoncom.CoInitialize()
                    self._co_initialized = True
                except Exception:
                    pass

            excel = win32com.client.DispatchEx("Excel.Application")
            excel.Visible = False
            excel.DisplayAlerts = False
            excel.ScreenUpdating = False
            try:
                excel.AutomationSecurity = _MSO_AUTOMATION_SECURITY_FORCE_DISABLE
            except Exception:
                pass
            self.excel = excel
        except Exception as exc:
            logger.warning("Excel COM unavailable for FormSsbomBatchSession (%s); using headless fallback.", exc)
            self.excel = None
        return self

    def __exit__(self, exc_type: Any, exc_val: Any, exc_tb: Any) -> None:
        if self.excel is not None:
            try:
                self.excel.Quit()
            except Exception:
                pass
            self.excel = None
        if self._co_initialized and threading.current_thread() is not threading.main_thread():
            try:
                import pythoncom

                pythoncom.CoUninitialize()
            except Exception:
                pass
        self._co_initialized = False


class FormSsbomTemplateBuilder:
    """Builds `BOM_<MachineCode>.xlsm` from `form_ssbom.xlsm` template."""

    def __init__(
        self,
        template_path: Path | str | None = None,
        base_dir: Path | str | None = None,
    ) -> None:
        self.custom_template_path = template_path
        self.base_dir = base_dir

    def resolve_template(self) -> Path:
        return resolve_form_ssbom_template(self.custom_template_path, base_dir=self.base_dir)

    def build_for_machine(
        self,
        machine_code: str,
        machine_dir: Path,
        plm_path: Path | None = None,
        r3_path: Path | None = None,
        staff_roster: list[Any] | None = None,
        fallback_cttt: list[dict[str, Any]] | None = None,
        fallback_msi: list[dict[str, Any]] | None = None,
        fallback_labels: list[dict[str, Any]] | None = None,
        overwrite: bool = True,
        archive_inputs: bool = True,
        session: FormSsbomBatchSession | None = None,
    ) -> Path:
        """Populate `BOM_<machine_code>.xlsm` in `machine_dir` from `form_ssbom.xlsm`."""
        machine_dir = Path(machine_dir)
        machine_dir.mkdir(parents=True, exist_ok=True)
        out_path = machine_dir / f"BOM_{machine_code}.xlsm"

        if out_path.exists():
            if not overwrite:
                return out_path
            self._backup_existing_bom(out_path, machine_dir / "capnhat" / "old")

        template_file = self.resolve_template()
        payload = collect_machine_member_payload(
            machine_code=machine_code,
            machine_dir=machine_dir,
            staff_roster=staff_roster,
            fallback_cttt=fallback_cttt,
            fallback_msi=fallback_msi,
            fallback_labels=fallback_labels,
        )
        plm_rows_13 = parse_raw_plm_to_13cols(plm_path)
        r3_rows_17 = parse_raw_r3_to_cs12_17cols(r3_path)

        shutil.copy2(str(template_file), str(out_path))

        own_session: FormSsbomBatchSession | None = None
        active_session = session
        if active_session is None:
            own_session = FormSsbomBatchSession()
            active_session = own_session.__enter__()

        try:
            built_via_com = False
            if active_session.excel is not None:
                built_via_com = self._populate_via_excel_com(
                    excel=active_session.excel,
                    out_path=out_path,
                    payload=payload,
                    plm_rows_13=plm_rows_13,
                    r3_rows_17=r3_rows_17,
                    raw_r3_path=r3_path,
                )
            if not built_via_com:
                self._populate_via_openpyxl(
                    out_path=out_path,
                    payload=payload,
                    plm_rows_13=plm_rows_13,
                    r3_rows_17=r3_rows_17,
                )
        finally:
            if own_session is not None:
                own_session.__exit__(None, None, None)

        if archive_inputs:
            self._archive_inputs_after_build(
                machine_dir=machine_dir,
                plm_path=plm_path,
                r3_path=r3_path,
            )

        return out_path

    @staticmethod
    def _backup_existing_bom(bom_path: Path, backup_dir: Path) -> Path | None:
        if not bom_path.exists():
            return None
        try:
            backup_dir.mkdir(parents=True, exist_ok=True)
            stamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
            dest = backup_dir / f"{bom_path.stem}_backup_{stamp}{bom_path.suffix}"
            shutil.copy2(str(bom_path), str(dest))
            return dest
        except Exception as exc:
            logger.warning("Could not backup existing BOM %s: %s", bom_path, exc)
            return None

    @staticmethod
    def _archive_inputs_after_build(
        machine_dir: Path,
        plm_path: Path | None,
        r3_path: Path | None,
    ) -> None:
        from src.services.bom_source_undo import record_archived_inputs_manifest

        capnhat_old = machine_dir / "capnhat" / "old"
        capnhat_old.mkdir(parents=True, exist_ok=True)

        moved_plm: list[str] = []
        moved_r3: list[str] = []
        moved_members: list[str] = []

        for label, raw_f in (("plm", plm_path), ("r3", r3_path)):
            if raw_f is not None and raw_f.exists() and raw_f.parent.resolve() != capnhat_old.resolve():
                try:
                    dest_raw = capnhat_old / raw_f.name
                    shutil.copy2(str(raw_f), str(dest_raw))
                    raw_f.unlink()
                    if label == "plm":
                        moved_plm.append(raw_f.name)
                    else:
                        moved_r3.append(raw_f.name)
                except Exception as exc:
                    logger.warning("Could not archive raw file %s: %s", raw_f, exc)

        active_member_files = [
            f for f in machine_dir.glob("*.xls*") if _is_member_workbook_file(f)
        ]
        if active_member_files:
            phutrach_dir = machine_dir / "phutrach"
            phutrach_dir.mkdir(parents=True, exist_ok=True)
            for mf in active_member_files:
                dest_mf = phutrach_dir / mf.name
                try:
                    if dest_mf.exists():
                        dest_mf.unlink()
                    shutil.move(str(mf), str(dest_mf))
                    moved_members.append(mf.name)
                except Exception as exc:
                    logger.warning("Could not archive member file %s to phutrach/: %s", mf, exc)

        if moved_plm or moved_r3 or moved_members:
            record_archived_inputs_manifest(machine_dir, moved_plm, moved_r3, moved_members)

    def _populate_via_excel_com(
        self,
        excel: Any,
        out_path: Path,
        payload: MemberConsolidatedPayload,
        plm_rows_13: list[list[Any]],
        r3_rows_17: list[list[Any]],
        raw_r3_path: Path | None = None,
    ) -> bool:
        wb_bom = None
        try:
            wb_bom = excel.Workbooks.Open(str(out_path.resolve()), UpdateLinks=0, ReadOnly=False)
            if wb_bom.ReadOnly:
                raise PermissionError(f"Workbook opened read-only (locked): {out_path}")

            # 1. Populate CTTT (A3:F<lr> and Q3:Q<lr>, preserving G..P & R..Y formulas)
            ws_cttt = wb_bom.Worksheets("CTTT")
            if ws_cttt.FilterMode:
                ws_cttt.ShowAllData()
            n_cttt = len(payload.cttt_rows)
            lr_cttt = max(3, n_cttt + 2)
            clear_end_cttt = max(9000, lr_cttt)
            ws_cttt.Range(f"A3:F{clear_end_cttt}").ClearContents()
            ws_cttt.Range(f"Q3:Q{clear_end_cttt}").ClearContents()

            if n_cttt > 0:
                af_data = [
                    (
                        r.get("SUB", ""),
                        r.get("TRANG CTTT", "01"),
                        coerce_excel_general_value(r.get("MÃ LINH KIỆN", "")),
                        r.get("TÊN LINH KIỆN", ""),
                        coerce_excel_general_value(r.get("SỐ LƯỢNG", 1)),
                        r.get("PHỤ TRÁCH", ""),
                    )
                    for r in payload.cttt_rows
                ]
                q_data = [(r.get("Giải thích", "") or None,) for r in payload.cttt_rows]
                ws_cttt.Range(f"A3:F{n_cttt + 2}").Value = af_data
                ws_cttt.Range(f"Q3:Q{n_cttt + 2}").Value = q_data

                if n_cttt + 2 > 9000:
                    ws_cttt.Range("G9000:P9000").AutoFill(
                        Destination=ws_cttt.Range(f"G9000:P{n_cttt + 2}")
                    )
                    ws_cttt.Range("R9000:Y9000").AutoFill(
                        Destination=ws_cttt.Range(f"R9000:Y{n_cttt + 2}")
                    )

                try:
                    ws_cttt.Range(f"C3:C{n_cttt + 2}").TextToColumns(
                        Destination=ws_cttt.Range("C3"),
                        DataType=_XL_DELIMITED,
                        TextQualifier=_XL_DOUBLE_QUOTE,
                        ConsecutiveDelimiter=False,
                        Tab=True,
                        Semicolon=False,
                        Comma=False,
                        Space=False,
                        Other=False,
                        FieldInfo=[(1, 1)],
                        TrailingMinusNumbers=True,
                    )
                except Exception as ttc_err:
                    logger.debug("CTTT TextToColumns skipped: %s", ttc_err)

            # 2. Populate R3 & create PivotTable3 at W1
            ws_r3 = wb_bom.Worksheets("R3")
            if ws_r3.FilterMode:
                ws_r3.ShowAllData()
            clear_end_r3 = max(5000, len(r3_rows_17) + 5)
            ws_r3.Range(f"A1:Q{clear_end_r3}").ClearContents()
            try:
                ws_r3.Range(f"W1:X{clear_end_r3}").Delete(Shift=_XL_TO_LEFT)
            except Exception:
                pass

            wrote_r3_native = False
            if (
                raw_r3_path is not None
                and safe_is_file(raw_r3_path)
                and not zipfile.is_zipfile(raw_r3_path)
                and len(r3_rows_17) >= 10
            ):
                # Native Excel Workbooks.Open for authentic SAP CS12 .xls formatting + alignment
                wb_r3 = None
                try:
                    wb_r3 = excel.Workbooks.Open(str(raw_r3_path.resolve()), UpdateLinks=0, ReadOnly=True)
                    ws_src_r3 = wb_r3.Worksheets(1)
                    lr_src_r3 = max(ws_src_r3.Cells(ws_src_r3.Rows.Count, 5).End(_XL_UP).Row + 1, 12)
                    found_rev = ws_src_r3.Range(f"F1:F{lr_src_r3}").Find(
                        What="RevLev", MatchCase=True, LookAt=_XL_WHOLE
                    )
                    if found_rev is None:
                        ws_src_r3.Columns("H:H").Delete(Shift=_XL_TO_LEFT)
                    else:
                        ws_src_r3.Columns("F:F").Insert(Shift=_XL_TO_RIGHT)
                        ws_src_r3.Columns("H:H").Delete(Shift=_XL_TO_LEFT)
                    ws_src_r3.Range(f"A1:Q{lr_src_r3}").Copy(Destination=ws_r3.Range(f"A1:Q{lr_src_r3}"))
                    wrote_r3_native = True
                    r3_last_row = lr_src_r3
                except Exception as r3_com_err:
                    logger.warning("Native Excel R3 copy fallback to array write: %s", r3_com_err)
                    r3_last_row = len(r3_rows_17)
                finally:
                    if wb_r3 is not None:
                        try:
                            wb_r3.Close(SaveChanges=False)
                        except Exception:
                            pass
            else:
                r3_last_row = len(r3_rows_17)

            if not wrote_r3_native and r3_rows_17:
                r3_tuples = [tuple(r[:17]) for r in r3_rows_17]
                ws_r3.Range(f"A1:Q{len(r3_tuples)}").Value = r3_tuples
                r3_last_row = len(r3_tuples)

            r3_pivot_end = max(2520, r3_last_row, 12)
            if r3_pivot_end > 2520:
                ws_r3.Range("T2520:U2520").AutoFill(
                    Destination=ws_r3.Range(f"T2520:U{r3_pivot_end}")
                )

            pc_r3 = wb_bom.PivotCaches().Create(
                SourceType=_XL_DATABASE,
                SourceData=f"R3!R11C20:R{r3_pivot_end}C21",
                Version=6,
            )
            pt_r3 = pc_r3.CreatePivotTable(
                TableDestination="R3!R1C23",
                TableName="PivotTable3",
                DefaultVersion=6,
            )
            pf_r3_code = pt_r3.PivotFields("PART CODE")
            pf_r3_code.Orientation = _XL_ROW_FIELD
            pf_r3_code.Position = 1
            pf_r3_data = pt_r3.AddDataField(pt_r3.PivotFields("Q.TY"), "Count of Q.TY", _XL_COUNT)
            pf_r3_data.Function = _XL_SUM
            pf_r3_data.Caption = "Sum of Q.TY"

            # 3. Populate PLM & configure pivot_table_plm at T1
            ws_plm = wb_bom.Worksheets("PLM")
            if ws_plm.FilterMode:
                ws_plm.ShowAllData()
            n_plm = len(plm_rows_13)
            lr_plm = max(2, n_plm + 1)
            clear_end_plm = max(5619, lr_plm)
            ws_plm.Range(f"A2:M{clear_end_plm}").ClearContents()
            ws_plm.Range(f"O2:Q{clear_end_plm}").ClearContents()

            pt_plm = ws_plm.PivotTables("pivot_table_plm")
            for df_idx in range(pt_plm.DataFields.Count, 0, -1):
                try:
                    pt_plm.DataFields(df_idx).Orientation = _XL_HIDDEN
                except Exception:
                    pass
            for rf_name in ("PART CODE", "Q.TY"):
                try:
                    pt_plm.PivotFields(rf_name).Orientation = _XL_HIDDEN
                except Exception:
                    pass

            if n_plm > 0:
                plm_tuples = [tuple(r[:13]) for r in plm_rows_13]
                ws_plm.Range(f"A2:M{n_plm + 1}").Value = plm_tuples
                if n_plm + 1 > 5619:
                    ws_plm.Range("N5619").AutoFill(
                        Destination=ws_plm.Range(f"N5619:N{n_plm + 1}")
                    )
                    ws_plm.Range("R5619:S5619").AutoFill(
                        Destination=ws_plm.Range(f"R5619:S{n_plm + 1}")
                    )
                    pc_plm_new = wb_bom.PivotCaches().Create(
                        SourceType=_XL_DATABASE,
                        SourceData=f"PLM!R1C18:R{n_plm + 1}C19",
                        Version=6,
                    )
                    pt_plm.ChangePivotCache(pc_plm_new)

                for col_let in ("C", "E", "L"):
                    try:
                        ws_plm.Range(f"{col_let}2:{col_let}{n_plm + 1}").TextToColumns(
                            Destination=ws_plm.Range(f"{col_let}2"),
                            DataType=_XL_DELIMITED,
                            TextQualifier=_XL_DOUBLE_QUOTE,
                            ConsecutiveDelimiter=False,
                            Tab=True,
                            Semicolon=False,
                            Comma=False,
                            Space=False,
                            Other=False,
                            FieldInfo=[(1, 1)],
                            TrailingMinusNumbers=True,
                        )
                    except Exception:
                        pass

            pf_plm_code = pt_plm.PivotFields("PART CODE")
            pf_plm_code.Orientation = _XL_ROW_FIELD
            pf_plm_code.Position = 1
            pf_plm_data = pt_plm.AddDataField(pt_plm.PivotFields("Q.TY"), "Count of Q.TY", _XL_COUNT)
            pf_plm_data.Function = _XL_SUM
            pf_plm_data.Caption = "Sum of Q.TY"
            pt_plm.PivotCache().Refresh()

            # 4. Populate MSI_7980_7990
            ws_msi = wb_bom.Worksheets("MSI_7980_7990")
            for c_idx in _MSI_EDITABLE_COLS:
                col_let = openpyxl.utils.get_column_letter(c_idx)
                ws_msi.Range(f"{col_let}2:{col_let}36").ClearContents()
            for r_slot, col_dict in payload.msi_slots.items():
                if 2 <= r_slot <= 36:
                    for c_idx, val in col_dict.items():
                        if c_idx in _MSI_EDITABLE_COLS and val is not None:
                            ws_msi.Cells(r_slot, c_idx).Value = coerce_excel_general_value(val)

            ws_msi.Range("A49:L500").ClearContents()
            if payload.label_7980_rows:
                rows_7980 = [
                    tuple(coerce_excel_general_value(v) for v in r[:6])
                    for r in payload.label_7980_rows
                ]
                ws_msi.Range(f"A49:F{48 + len(rows_7980)}").Value = rows_7980
            if payload.label_7990_rows:
                rows_7990 = [
                    tuple(coerce_excel_general_value(v) for v in r[:6])
                    for r in payload.label_7990_rows
                ]
                ws_msi.Range(f"G49:L{48 + len(rows_7990)}").Value = rows_7990

            # 5. Expand CTTT_Total PivotCache if CTTT exceeds default 2891 rows
            if n_cttt + 2 > 2891 and "CTTT_Total" in [
                wb_bom.Worksheets(i).Name for i in range(1, wb_bom.Worksheets.Count + 1)
            ]:
                try:
                    ws_tot = wb_bom.Worksheets("CTTT_Total")
                    if ws_tot.PivotTables().Count >= 1:
                        pt_tot = ws_tot.PivotTables(1)
                        pc_tot = wb_bom.PivotCaches().Create(
                            SourceType=_XL_DATABASE,
                            SourceData=f"CTTT!R2C24:R{n_cttt + 2}C25",
                            Version=6,
                        )
                        pt_tot.ChangePivotCache(pc_tot)
                except Exception as tot_err:
                    logger.warning("Could not expand CTTT_Total PivotCache: %s", tot_err)

            wb_bom.RefreshAll()
            try:
                excel.CalculateUntilAsyncQueriesDone()
                excel.Calculate()
            except Exception:
                pass

            wb_bom.Save()
            wb_bom.Close(SaveChanges=False)
            wb_bom = None
            return True
        except Exception as exc:
            logger.warning("Excel COM build failed for %s (%s); falling back to openpyxl.", out_path, exc)
            return False
        finally:
            if wb_bom is not None:
                try:
                    wb_bom.Close(SaveChanges=False)
                except Exception:
                    pass

    def _populate_via_openpyxl(
        self,
        out_path: Path,
        payload: MemberConsolidatedPayload,
        plm_rows_13: list[list[Any]],
        r3_rows_17: list[list[Any]],
    ) -> None:
        """Headless openpyxl fallback preserving VBA, formulas, and pre-populating Pivot lookup columns."""
        wb = openpyxl.load_workbook(out_path, keep_vba=True)
        try:
            # 1. CTTT
            ws_cttt = wb["CTTT"]
            cttt_totals: dict[Any, float] = {}
            for idx, r in enumerate(payload.cttt_rows, start=3):
                code_coerced = coerce_excel_general_value(r.get("MÃ LINH KIỆN", ""))
                qty_coerced = coerce_excel_general_value(r.get("SỐ LƯỢNG", 1))
                ws_cttt.cell(row=idx, column=1, value=r.get("SUB", ""))
                ws_cttt.cell(row=idx, column=2, value=r.get("TRANG CTTT", "01"))
                ws_cttt.cell(row=idx, column=3, value=code_coerced)
                ws_cttt.cell(row=idx, column=4, value=r.get("TÊN LINH KIỆN", ""))
                ws_cttt.cell(row=idx, column=5, value=qty_coerced)
                ws_cttt.cell(row=idx, column=6, value=r.get("PHỤ TRÁCH", ""))
                exp_str = r.get("Giải thích", "")
                ws_cttt.cell(row=idx, column=17, value=exp_str if exp_str else None)
                if code_coerced is not None:
                    try:
                        q_num = float(qty_coerced or 0)
                    except (ValueError, TypeError):
                        q_num = 0.0
                    cttt_totals[code_coerced] = cttt_totals.get(code_coerced, 0.0) + q_num

            # 2. PLM + headless T:U summary
            ws_plm = wb["PLM"]
            plm_totals: dict[Any, float] = {}
            for idx, r13 in enumerate(plm_rows_13, start=2):
                for c_idx, val in enumerate(r13[:13], start=1):
                    ws_plm.cell(row=idx, column=c_idx, value=val)
                code_v = r13[2]
                qty_v = r13[4]
                if code_v is not None and str(code_v).strip() != "":
                    try:
                        q_num = float(qty_v or 0)
                    except (ValueError, TypeError):
                        q_num = 0.0
                    plm_totals[code_v] = plm_totals.get(code_v, 0.0) + q_num

            ws_plm.cell(row=1, column=20, value="Row Labels")
            ws_plm.cell(row=1, column=21, value="Sum of Q.TY")
            for p_idx, (k_code, q_sum) in enumerate(plm_totals.items(), start=2):
                ws_plm.cell(row=p_idx, column=20, value=k_code)
                ws_plm.cell(row=p_idx, column=21, value=int(q_sum) if q_sum.is_integer() else q_sum)

            # 3. R3 + headless W:X summary
            ws_r3 = wb["R3"]
            r3_totals: dict[Any, float] = {}
            for r_idx, r17 in enumerate(r3_rows_17, start=1):
                for c_idx, val in enumerate(r17[:17], start=1):
                    ws_r3.cell(row=r_idx, column=c_idx, value=val)
                if r_idx >= 12:
                    code_v = r17[4]
                    qty_v = r17[9]
                    if code_v is not None and str(code_v).strip() != "":
                        try:
                            q_num = float(qty_v or 0)
                        except (ValueError, TypeError):
                            q_num = 0.0
                        r3_totals[code_v] = r3_totals.get(code_v, 0.0) + q_num

            ws_r3.cell(row=1, column=23, value="Row Labels")
            ws_r3.cell(row=1, column=24, value="Sum of Q.TY")
            for p_idx, (k_code, q_sum) in enumerate(r3_totals.items(), start=2):
                ws_r3.cell(row=p_idx, column=23, value=k_code)
                ws_r3.cell(row=p_idx, column=24, value=int(q_sum) if q_sum.is_integer() else q_sum)

            # 4. MSI_7980_7990
            ws_msi = wb["MSI_7980_7990"]
            for r_slot in range(2, 37):
                for c_idx in _MSI_EDITABLE_COLS:
                    ws_msi.cell(row=r_slot, column=c_idx, value=None)
            for r_slot, col_dict in payload.msi_slots.items():
                if 2 <= r_slot <= 36:
                    for c_idx, val in col_dict.items():
                        if c_idx in _MSI_EDITABLE_COLS and val is not None:
                            ws_msi.cell(row=r_slot, column=c_idx, value=coerce_excel_general_value(val))

            for r_lbl in range(49, 120):
                for c_idx in range(1, 13):
                    ws_msi.cell(row=r_lbl, column=c_idx, value=None)
            for offset, r7980 in enumerate(payload.label_7980_rows):
                for c_off, val in enumerate(r7980[:6], start=1):
                    ws_msi.cell(row=49 + offset, column=c_off, value=coerce_excel_general_value(val))
            for offset, r7990 in enumerate(payload.label_7990_rows):
                for c_off, val in enumerate(r7990[:6], start=7):
                    ws_msi.cell(row=49 + offset, column=c_off, value=coerce_excel_general_value(val))

            # 5. CTTT_Total A:B headless summary
            if "CTTT_Total" in wb.sheetnames and cttt_totals:
                ws_tot = wb["CTTT_Total"]
                for t_idx, (k_code, q_sum) in enumerate(cttt_totals.items(), start=2):
                    ws_tot.cell(row=t_idx, column=1, value=k_code)
                    ws_tot.cell(row=t_idx, column=2, value=int(q_sum) if q_sum.is_integer() else q_sum)

            wb.save(out_path)
            ensure_valid_xlsm_file(out_path)
        finally:
            wb.close()
