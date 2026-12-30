"""Unified member CTTT / MSI / Label workbook discovery & row parsing.

Shared single source of truth used by both `FormSsbomTemplateBuilder` and
`LeaderWorkspaceView` so header filtering, `phutrach/` + root merging by stem,
locale quantity parsing, and legacy `.xls` support stay 100% consistent.
"""

from __future__ import annotations

import logging
import os
from pathlib import Path
from typing import Any, Sequence

import openpyxl

from src.core.number_utils import normalize_part_code_str, parse_quantity
from src.core.path_utils import safe_is_dir

logger = logging.getLogger(__name__)

_CTTT_HEADER_SKIP_TOKENS = frozenset({
    "NONE",
    "NAN",
    "MÃ LINH KIỆN",
    "MÃ LK",
    "PART NUMBER",
    "PARTS NO",
    "PART CODE",
    "ITEM ID",
})

_EXCEL_EXTENSIONS = frozenset({".xlsm", ".xlsx", ".xls"})


def _cell_at(row_vals: Sequence[Any], col_1based: int) -> Any:
    return row_vals[col_1based - 1] if len(row_vals) >= col_1based else None


def is_member_workbook_name(name: str) -> bool:
    """Return True if a filename represents an engineer CTTT workbook (not BOM/PLM/R3/temp)."""
    if not name or name.startswith(("~$", ".~")):
        return False
    ext = Path(name).suffix.lower()
    if ext not in _EXCEL_EXTENSIONS:
        return False
    upper = name.upper()
    if upper.startswith(("BOM_", "BOM ", "PLM", "R3", "TONGHOP")):
        return False
    if any(tok in upper for tok in ("TONGHOP", "FORM_SSBOM")):
        return False
    return True


def is_member_workbook_file(f_path: Path) -> bool:
    """Return True if `f_path` is an existing engineer CTTT workbook."""
    if not f_path.is_file():
        return False
    return is_member_workbook_name(f_path.name)


def discover_member_workbooks(machine_dir: Path) -> list[Path]:
    """Merge engineer workbooks from `<machine_dir>/phutrach/` and `<machine_dir>/` by stem.

    Files directly in `<machine_dir>/` override same-stem archived copies in `phutrach/`,
    while preserving all other engineers' archived files in `phutrach/`.
    """
    files_by_stem: dict[str, Path] = {}

    def _scan_dir(folder: Path) -> None:
        if not safe_is_dir(folder):
            return
        try:
            with os.scandir(folder) as it:
                entries = sorted(it, key=lambda e: e.name.lower())
                for entry in entries:
                    if not is_member_workbook_name(entry.name):
                        continue
                    try:
                        if not entry.is_file(follow_symlinks=False):
                            continue
                    except OSError:
                        continue
                    p = Path(entry.path)
                    files_by_stem[p.stem.lower()] = p
        except OSError:
            pass

    _scan_dir(machine_dir / "phutrach")
    _scan_dir(machine_dir)
    return [files_by_stem[k] for k in sorted(files_by_stem.keys())]


def parse_cttt_rows_from_grid(
    raw_rows: Sequence[Sequence[Any]],
    *,
    machine_code: str,
    engineer_name: str,
    default_sub: str = "HONTAI",
) -> list[dict[str, Any]]:
    """Parse raw CTTT rows (starting from row 3 of sheet CTTT) into canonical dicts."""
    out: list[dict[str, Any]] = []
    for row in raw_rows:
        p_code = normalize_part_code_str(_cell_at(row, 3))
        if not p_code or p_code in _CTTT_HEADER_SKIP_TOKENS:
            continue

        raw_sub = str(_cell_at(row, 1) or "").strip()
        sub_val = raw_sub if raw_sub and raw_sub.upper() not in ("NONE", "NAN") else default_sub

        page_val = _cell_at(row, 2)
        page_str = (
            str(page_val).strip()
            if page_val is not None and str(page_val).strip() and str(page_val).strip().upper() not in ("NONE", "NAN")
            else "01"
        )

        part_name_raw = _cell_at(row, 4)
        part_name = (
            str(part_name_raw).strip()
            if part_name_raw is not None and str(part_name_raw).strip().upper() not in ("NONE", "NAN")
            else ""
        )

        raw_qty = _cell_at(row, 5)
        if raw_qty is None or str(raw_qty).strip() == "":
            qty_val: float | int = 0
        else:
            qty_f = parse_quantity(raw_qty, default=0.0)
            qty_val = int(qty_f) if float(qty_f).is_integer() else qty_f

        explain_raw = _cell_at(row, 15)
        explain_str = (
            str(explain_raw).strip()
            if explain_raw is not None and str(explain_raw).strip().upper() not in ("NONE", "NAN")
            else ""
        )

        out.append({
            "machine_code": machine_code,
            "SUB": sub_val,
            "TRANG CTTT": page_str,
            "MÃ LINH KIỆN": p_code,
            "TÊN LINH KIỆN": part_name,
            "SỐ LƯỢNG": qty_val,
            "PHỤ TRÁCH": engineer_name,
            "Giải thích": explain_str,
        })
    return out


def read_member_workbook_raw_sheets(
    f_path: Path,
) -> tuple[list[tuple[Any, ...]], list[tuple[int, tuple[Any, ...]]], list[tuple[Any, ...]]]:
    """Read (cttt_rows_from_r3, msi_indexed_rows_r2_36, label_rows_from_r2) supporting .xlsx/.xlsm/.xls."""
    ext = f_path.suffix.lower()
    if ext == ".xls":
        import pandas as pd

        try:
            sheets = pd.read_excel(f_path, sheet_name=None, header=None)
        except Exception as exc:
            raise ValueError(
                f"Không thể đọc file thành viên định dạng cũ .xls '{f_path.name}': {exc}"
            ) from exc

        cttt_rows: list[tuple[Any, ...]] = []
        msi_rows: list[tuple[int, tuple[Any, ...]]] = []
        lbl_rows: list[tuple[Any, ...]] = []

        cttt_name = "CTTT" if "CTTT" in sheets else (next(iter(sheets)) if sheets else None)
        if cttt_name is not None:
            df_c = sheets[cttt_name]
            for r_vals in df_c.iloc[2:, :16].itertuples(index=False, name=None):
                cttt_rows.append(tuple(None if pd.isna(v) else v for v in r_vals))
        if "MSI" in sheets:
            df_m = sheets["MSI"]
            for offset, r_vals in enumerate(df_m.iloc[1:36, :12].itertuples(index=False, name=None), start=2):
                msi_rows.append((offset, tuple(None if pd.isna(v) else v for v in r_vals)))
        if "Label_7980_7990" in sheets:
            df_l = sheets["Label_7980_7990"]
            for r_vals in df_l.iloc[1:, :12].itertuples(index=False, name=None):
                lbl_rows.append(tuple(None if pd.isna(v) else v for v in r_vals))
        return cttt_rows, msi_rows, lbl_rows

    wb = openpyxl.load_workbook(f_path, data_only=True, read_only=True)
    try:
        cttt_rows = []
        ws_cttt = (
            wb["CTTT"]
            if "CTTT" in wb.sheetnames
            else (wb.worksheets[0] if wb.worksheets else None)
        )
        if ws_cttt is not None:
            cttt_rows = [tuple(r) for r in ws_cttt.iter_rows(min_row=3, max_col=16, values_only=True)]

        msi_rows = []
        if "MSI" in wb.sheetnames:
            ws_msi = wb["MSI"]
            for r_idx, r in enumerate(
                ws_msi.iter_rows(min_row=2, max_row=36, max_col=12, values_only=True),
                start=2,
            ):
                msi_rows.append((r_idx, tuple(r)))

        lbl_rows = []
        if "Label_7980_7990" in wb.sheetnames:
            ws_lbl = wb["Label_7980_7990"]
            lbl_rows = [tuple(r) for r in ws_lbl.iter_rows(min_row=2, max_col=12, values_only=True)]

        return cttt_rows, msi_rows, lbl_rows
    finally:
        wb.close()
