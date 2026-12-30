"""Explanation Inheritance and Multi-Version Archiving Engine.

Authoritative implementation for Feature F13/F14/F15/F16:
- Implements legacy ham_match_index_mix algorithm (from capnhat_PLM_R3.bas lines 315-388):
  * Matches Item ID (Col C) between new BOM and historical PLM sheet.
  * Preserves Explanation (Col O / giai_thich).
  * Preserves Responsible Person (Col P / phu_trach).
  * Preserves Manager Check Status (Col Q / quan_ly_check).
  * Leaves new / unmatched parts cleanly empty ("") without 'NaN'.
- Multi-version sheet archiving:
  * Creates PLM_old if not present.
  * Increments to PLM_old_1, PLM_old_2... if PLM_old already exists.
  * Preserves historical sheets without overwriting past versions.
- Raw file archival:
  * Moves superseded PLM and R3 exports to 'capnhat\\old\\'.
- Formula maintenance & Pivot Table cache refresh:
  * Populates Col R (=IF(C{r}="","",C{r})) and Col S (=IF(E{r}="","",E{r})).
  * Refreshes Pivot Tables via win32com with graceful headless fallback.
"""

from __future__ import annotations

import copy
from dataclasses import dataclass, field
import datetime
import logging
import os
from pathlib import Path
import shutil
import threading
from typing import Any

import openpyxl
from openpyxl.worksheet.worksheet import Worksheet
import pandas as pd

from src.core.excel_com import start_private_excel
from src.core.number_utils import normalize_part_code_str, parse_quantity

logger = logging.getLogger(__name__)


@dataclass
class ExplanationRecord:
    """Stored explanation and verification metadata for an engineering part."""

    part_code: str
    explanation: str = ""
    person_in_charge: str = ""
    manager_check: str = ""


@dataclass
class InheritanceSummary:
    """Result summary of the explanation inheritance migration process."""

    total_new_parts: int
    inherited_count: int
    new_unannotated_count: int
    archived_sheet_name: str
    archived_files: list[Path] = field(default_factory=list)
    success: bool = True
    message: str = ""


_VBA_SUFFIXES = (".xlsm", ".xltm")
_MSO_AUTOMATION_SECURITY_FORCE_DISABLE = 3


def _col_letter(n: int) -> str:
    from openpyxl.utils import get_column_letter

    return get_column_letter(n)


def backup_workbook(wb_path: Path, backup_dir: Path) -> Path:
    """Copy workbook to backup_dir before any write so the user can always recover."""
    backup_dir.mkdir(parents=True, exist_ok=True)
    stamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
    dest = backup_dir / f"{wb_path.stem}_backup_{stamp}{wb_path.suffix}"
    shutil.copy2(wb_path, dest)
    logger.info("Backed up workbook to %s", dest)
    return dest


def excel_com_update_sheet(
    wb_path: Path,
    sheet_name: str,
    archive_name: str,
    rows: list[list[Any]],
    n_cols: int,
    headers: list[str] | None = None,
) -> bool:
    """Archive + rewrite a sheet through real Excel (preserves VBA, buttons, shapes, pivots).

    Returns False when Excel COM is unavailable so the caller can fall back to openpyxl.
    Raises on genuine Excel errors (e.g. file locked) to avoid silently corrupting data.
    """
    if os.environ.get("SSBOM_DISABLE_EXCEL_COM") == "1":
        return False
    try:
        import pythoncom
        import win32com.client
    except ImportError:
        return False

    pythoncom.CoInitialize()
    excel = None
    wb = None
    try:
        try:
            # DispatchEx: private instance, never attaches to / quits the user's open Excel.
            excel = start_private_excel()
        except Exception as exc:
            logger.info("Excel COM unavailable (%s); falling back to openpyxl", exc)
            return False

        excel.Visible = False
        excel.DisplayAlerts = False
        excel.ScreenUpdating = False
        try:
            excel.AutomationSecurity = _MSO_AUTOMATION_SECURITY_FORCE_DISABLE
        except Exception:
            pass

        try:
            wb = excel.Workbooks.Open(str(wb_path.resolve()), UpdateLinks=0, ReadOnly=False)
        except Exception as exc:
            logger.warning("Excel cannot open %s (%s); falling back to openpyxl", wb_path.name, exc)
            return False
        if wb.ReadOnly:
            raise PermissionError(f"File đang được mở bởi người khác hoặc chỉ đọc: {wb_path.name}")

        def sheet_names() -> list[str]:
            return [wb.Worksheets(i).Name for i in range(1, wb.Worksheets.Count + 1)]

        names = sheet_names()
        if sheet_name in names:
            ws = wb.Worksheets(sheet_name)
        else:
            ws = wb.Worksheets.Add(pythoncom.Empty, wb.Worksheets(wb.Worksheets.Count))
            ws.Name = sheet_name
            names = sheet_names()

        # Worksheet.Copy(Before, After) — positional: late-bound COM drops the After= keyword
        # and would copy into a brand-new workbook instead.
        ws.Copy(pythoncom.Empty, wb.Worksheets(wb.Worksheets.Count))
        added = [n for n in sheet_names() if n not in names]
        if len(added) != 1:
            raise RuntimeError(f"Không tạo được sheet lưu trữ cho '{sheet_name}' (added={added})")
        wb.Worksheets(added[0]).Name = archive_name

        if headers and not str(ws.Range("A1").Value or "").strip():
            ws.Range(ws.Cells(1, 1), ws.Cells(1, len(headers))).Value = [headers]

        # Active AutoFilter: ClearContents / Value= only touch VISIBLE rows -> scrambled data.
        had_filter = bool(ws.FilterMode)
        if had_filter:
            ws.ShowAllData()

        last_col = _col_letter(n_cols)
        used = ws.UsedRange
        last_row = max(used.Row + used.Rows.Count - 1, len(rows) + 1, 2)
        ws.Range(f"A2:{last_col}{last_row}").ClearContents()

        if rows:
            data = [tuple("" if v is None else v for v in r) for r in rows]
            ws.Range(f"A2:{last_col}{len(rows) + 1}").Value = data
            if sheet_name == "PLM":
                if len(rows) + 1 > 5619:
                    try:
                        ws.Range("N5619").AutoFill(
                            Destination=ws.Range(f"N5619:N{len(rows) + 1}")
                        )
                        ws.Range("R5619:S5619").AutoFill(
                            Destination=ws.Range(f"R5619:S{len(rows) + 1}")
                        )
                        pt_plm = ws.PivotTables("pivot_table_plm")
                        pc_plm_new = wb.PivotCaches().Create(
                            SourceType=1,
                            SourceData=f"PLM!R1C18:R{len(rows) + 1}C19",
                            Version=6,
                        )
                        pt_plm.ChangePivotCache(pc_plm_new)
                    except Exception as pv_err:
                        logger.warning("Could not expand PLM PivotCache beyond 5619 rows: %s", pv_err)
                for col_let in ("C", "E", "L"):
                    try:
                        ws.Range(f"{col_let}2:{col_let}{len(rows) + 1}").TextToColumns(
                            Destination=ws.Range(f"{col_let}2"),
                            DataType=1,
                            TextQualifier=1,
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
                        logger.debug("PLM TextToColumns skipped for col %s: %s", col_let, ttc_err)

        if had_filter:
            try:
                ws.AutoFilter.ApplyFilter()
            except Exception as exc:
                logger.warning("Could not re-apply AutoFilter on '%s': %s", sheet_name, exc)

        try:
            wb.RefreshAll()
            excel.CalculateUntilAsyncQueriesDone()
        except Exception as exc:
            logger.warning("Pivot refresh failed (data still saved): %s", exc)

        wb.Save()
        logger.info("Excel COM updated sheet '%s' in %s", sheet_name, wb_path)
        return True
    finally:
        if wb is not None:
            try:
                wb.Close(SaveChanges=False)
            except Exception:
                pass
        if excel is not None:
            try:
                excel.Quit()
            except Exception:
                pass
        if threading.current_thread() is not threading.main_thread():
            pythoncom.CoUninitialize()


def load_workbook_preserving(wb_path: Path) -> openpyxl.Workbook:
    """openpyxl fallback: keep VBA so a .xlsm stays a valid macro-enabled package."""
    return openpyxl.load_workbook(wb_path, keep_vba=wb_path.suffix.lower() in _VBA_SUFFIXES)


class InheritanceEngine:
    """Carries over human annotations from historical BOM sheets to updated exports."""

    R3_HEADERS = [
        "Level",
        "Component (Material)",
        "Object Description",
        "Component Quantity",
        "Unit of Measure",
        "Revision Level (RevLev)",
        "Valid From",
        "Valid To",
    ]

    @staticmethod
    def _build_plm_rows(
        df_inherited: pd.DataFrame,
        preserve_reverse_vlookup: bool = False,
    ) -> tuple[list[list[Any]], int, int]:
        """Build PLM rows A..S (19 cols). Returns (rows, inherited_count, new_unannotated_count)."""
        from src.core.excel_com import coerce_excel_general_value
        from src.core.number_utils import parse_quantity

        rows: list[list[Any]] = []
        inherited = unannotated = 0
        for i, (_, rd) in enumerate(df_inherited.iterrows()):
            r = i + 2
            qty_val: Any = parse_quantity(rd.get("quantity", 1.0), default=1.0)
            raw_code: Any = str(rd.get("item_id", "")).strip()
            raw_rev: Any = rd.get("revision", "")
            raw_level = rd.get("level", 1)
            try:
                lvl_int = int(float(raw_level))
            except (ValueError, TypeError):
                lvl_int = 1
            if preserve_reverse_vlookup:
                raw_code = coerce_excel_general_value(raw_code)
                qty_val = coerce_excel_general_value(qty_val)
                raw_rev = coerce_excel_general_value(raw_rev)
            # Keep Row 2 (Level 0 root machine) Col N blank to match form_ssbom.xlsm and avoid false #N/A
            col_n_val = (
                f"=VLOOKUP(C{r},CTTT!C:E,3,0)"
                if (preserve_reverse_vlookup and not (r == 2 and lvl_int == 0))
                else None
            )
            exp_val = str(rd.get("giai_thich", "")).strip()
            pic_val = str(rd.get("phu_trach", "")).strip()
            mgr_val = str(rd.get("quan_ly_check", "")).strip()
            rows.append([
                coerce_excel_general_value(rd.get("level", 1)) if preserve_reverse_vlookup else rd.get("level", 1),
                rd.get("item_type", "Part"),
                raw_code,
                str(rd.get("has_children", "False")),
                qty_val,
                rd.get("first_parts", ""),
                rd.get("second_bom_flag", ""),
                rd.get("effectivity", rd.get("occurrence_effectivities", "")),
                rd.get("project_list", rd.get("item_revision_projects_list", "")),
                rd.get("item_name", ""),
                rd.get("notice_no", ""),
                raw_rev,
                rd.get("item_rev_status", ""),
                col_n_val,
                exp_val or None,
                pic_val or None,
                mgr_val or None,
                f'=IF(C{r}="","",C{r})',
                f'=IF(E{r}="","",E{r})',
            ])
            if exp_val or pic_val or mgr_val:
                inherited += 1
            else:
                unannotated += 1
        return [[InheritanceEngine._clean(v) for v in row] for row in rows], inherited, unannotated

    @staticmethod
    def _clean(v: Any) -> Any:
        """Convert pandas/numpy scalars & NaN into plain Python values safe for COM/openpyxl."""
        if v is None:
            return None
        try:
            if pd.isna(v):
                return None
        except (TypeError, ValueError):
            pass
        if hasattr(v, "item"):
            return v.item()
        return v

    @staticmethod
    def _build_r3_rows(df_new: pd.DataFrame) -> list[list[Any]]:
        """Build R3 rows A..U (21 cols): data in A..H, pivot helper formulas in T/U."""

        def text(rd: Any, *keys: str, default: str = "") -> str:
            for k in keys:
                if k in rd and not pd.isna(rd[k]):
                    return str(rd[k]).strip()
            return default

        rows: list[list[Any]] = []
        for i, (_, rd) in enumerate(df_new.reset_index(drop=True).iterrows()):
            r = i + 2
            lvl = rd.get("level", rd.get("Level", 1))
            try:
                lvl_val = int(lvl) if pd.notna(lvl) else 1
            except (ValueError, TypeError):
                lvl_val = 1
            qty = rd.get("quantity", rd.get("Component Quantity", 0.0))
            try:
                qty_val = float(qty) if pd.notna(qty) else 0.0
            except (ValueError, TypeError):
                qty_val = 0.0
            row: list[Any] = [None] * 21
            row[0] = lvl_val
            row[1] = text(rd, "material", "part_code", "Component")
            row[2] = text(rd, "description", "part_name", "Object Description")
            row[3] = qty_val
            row[4] = text(rd, "uom", "Unit of Measure") or "PC"
            row[5] = text(rd, "revision", "rev_r3", "RevLev")
            row[6] = text(rd, "valid_from", "Valid From")
            row[7] = text(rd, "valid_to", "Valid To")
            row[19] = f'=IF(B{r}="","",B{r})'
            row[20] = f'=IF(D{r}="","",D{r})'
            rows.append(row)
        return rows

    @staticmethod
    def _write_rows_openpyxl(
        wb_path: Path,
        sheet_name: str,
        archive_name: str,
        rows: list[list[Any]],
        n_cols: int,
        headers: list[str] | None = None,
    ) -> None:
        """Fallback when Excel is unavailable. keep_vba keeps .xlsm valid (form buttons may be lost)."""
        logger.warning(
            "Excel COM unavailable: writing '%s' via openpyxl (form controls/shapes may not be preserved)",
            sheet_name,
        )
        wb = load_workbook_preserving(wb_path)
        try:
            ws = wb[sheet_name] if sheet_name in wb.sheetnames else wb.create_sheet(title=sheet_name)
            if (ws.max_row or 0) <= 500:
                try:
                    wb.copy_worksheet(ws).title = archive_name
                except Exception as copy_err:
                    logger.warning("copy_worksheet error (%s), using value copy", copy_err)
                    ws_archive = wb.create_sheet(title=archive_name)
                    for row in ws.iter_rows():
                        for cell in row:
                            if cell.value is not None:
                                ws_archive.cell(row=cell.row, column=cell.column, value=cell.value)
            else:
                ws_archive = wb.create_sheet(title=archive_name)
                for (r_k, c_k), cell in ws._cells.items():
                    if cell.value is not None:
                        ws_archive.cell(row=r_k, column=c_k, value=cell.value)

            if headers and not str(ws.cell(row=1, column=1).value or "").strip():
                for c, h in enumerate(headers, start=1):
                    ws.cell(row=1, column=c, value=h)

            for (r_k, c_k), cell in list(ws._cells.items()):
                if r_k >= 2 and c_k <= n_cols and cell.value is not None:
                    cell.value = None
            for i, row in enumerate(rows):
                for c, v in enumerate(row, start=1):
                    if v is not None:
                        ws.cell(row=i + 2, column=c).value = v

            # Recompute headless PLM pivot summary in T:U (cols 20..21) so CTTT!G VLOOKUP never reads stale PLM quantities
            if sheet_name == "PLM":
                from src.core.number_utils import parse_quantity

                for (r_k, c_k), cell in list(ws._cells.items()):
                    if c_k in (20, 21) and cell.value is not None:
                        cell.value = None
                plm_totals: dict[Any, float] = {}
                for r_vals in rows:
                    if len(r_vals) >= 5:
                        code_v = r_vals[2]
                        if code_v is not None and str(code_v).strip() != "":
                            q_num = parse_quantity(r_vals[4], default=0.0)
                            plm_totals[code_v] = plm_totals.get(code_v, 0.0) + q_num
                ws.cell(row=1, column=20, value="Row Labels")
                ws.cell(row=1, column=21, value="Sum of Q.TY")
                for p_idx, (k_code, q_sum) in enumerate(plm_totals.items(), start=2):
                    ws.cell(row=p_idx, column=20, value=k_code)
                    ws.cell(row=p_idx, column=21, value=int(q_sum) if float(q_sum).is_integer() else q_sum)

            wb.save(wb_path)
            from src.reporting.excel_generator import ensure_valid_xlsm_file
            ensure_valid_xlsm_file(wb_path)
        finally:
            wb.close()

    @staticmethod
    def match_index_mix(
        df_new: pd.DataFrame,
        df_old: pd.DataFrame,
        key_column: str = "item_id",
    ) -> pd.DataFrame:
        """Pure-Python vectorized implementation of legacy ham_match_index_mix.

        Matches parts by Item ID / Part Code (Col C) and migrates:
        - Explanation (Col O -> giai_thich)
        - Person in Charge (Col P -> phu_trach)
        - Manager Check (Col Q -> quan_ly_check)

        Args:
            df_new: DataFrame of newly ingested BOM items.
            df_old: DataFrame of historical BOM items with existing annotations.
            key_column: Column name containing part code / item id in df_new.

        Returns:
            pd.DataFrame: df_new enriched with inherited annotations in Col O, P, Q.
        """
        df_res = df_new.copy()
        if df_res.empty:
            if "giai_thich" not in df_res.columns:
                df_res["giai_thich"] = pd.Series(dtype="object")
            if "phu_trach" not in df_res.columns:
                df_res["phu_trach"] = pd.Series(dtype="object")
            if "quan_ly_check" not in df_res.columns:
                df_res["quan_ly_check"] = pd.Series(dtype="object")
            return df_res

        # Resolve key column in df_new
        clean_key = "_clean_key_match"
        if key_column in df_res.columns:
            actual_new_key = key_column
        else:
            actual_new_key = next(
                (
                    c
                    for c in df_res.columns
                    if any(
                        k in str(c).lower()
                        for k in ["item_id", "part_code", "part code", "mã", "code", "item id"]
                    )
                ),
                df_res.columns[0],
            )

        # Build list of normalized search keys directly (avoid mutating/dropping columns)
        search_keys = [normalize_part_code_str(x) for x in df_res[actual_new_key]]

        # If df_old is empty, populate empty strings for all rows
        if df_old is None or df_old.empty:
            df_res["giai_thich"] = [""] * len(df_res)
            df_res["phu_trach"] = [""] * len(df_res)
            df_res["quan_ly_check"] = [""] * len(df_res)
            return df_res

        # Resolve columns in df_old
        old_key_col = next(
            (
                c
                for c in df_old.columns
                if any(
                    k in str(c).lower()
                    for k in [
                        "item_id",
                        "part_code",
                        "part code",
                        "mã",
                        "code",
                        "item id",
                        "col c",
                    ]
                )
            ),
            df_old.columns[0],
        )

        old_exp_col = next(
            (
                c
                for c in df_old.columns
                if any(
                    k in str(c).lower()
                    for k in [
                        "giai_thich",
                        "giải thích",
                        "explanation",
                        "note",
                        "gt",
                        "col o",
                    ]
                )
            ),
            None,
        )

        old_pic_col = next(
            (
                c
                for c in df_old.columns
                if any(
                    k in str(c).lower()
                    for k in [
                        "phu_trach",
                        "phụ trách",
                        "person",
                        "author",
                        "tennpt",
                        "col p",
                    ]
                )
            ),
            None,
        )

        old_mgr_col = next(
            (
                c
                for c in df_old.columns
                if any(
                    k in str(c).lower()
                    for k in [
                        "quan_ly_check",
                        "quản lý",
                        "manager",
                        "check_ql",
                        "quanly",
                        "col q",
                    ]
                )
            ),
            None,
        )

        # Build lookup table preferring first non-empty annotation per part_code
        lookup: dict[str, tuple[str, str, str]] = {}
        for _, row in df_old.iterrows():
            k = normalize_part_code_str(row[old_key_col])
            if not k:
                continue

            exp = ""
            if old_exp_col and pd.notna(row[old_exp_col]):
                s_val = str(row[old_exp_col]).strip()
                if s_val.lower() not in ("nan", "none"):
                    exp = s_val

            pic = ""
            if old_pic_col and pd.notna(row[old_pic_col]):
                s_val = str(row[old_pic_col]).strip()
                if s_val.lower() not in ("nan", "none"):
                    pic = s_val

            mgr = ""
            if old_mgr_col and pd.notna(row[old_mgr_col]):
                s_val = str(row[old_mgr_col]).strip()
                if s_val.lower() not in ("nan", "none"):
                    mgr = s_val

            if k not in lookup:
                lookup[k] = (exp, pic, mgr)
            else:
                prev_exp, prev_pic, prev_mgr = lookup[k]
                lookup[k] = (prev_exp or exp, prev_pic or pic, prev_mgr or mgr)

        explanations: list[str] = []
        persons: list[str] = []
        mgr_checks: list[str] = []

        for k in search_keys:
            if k in lookup:
                rec = lookup[k]
                explanations.append(rec[0])
                persons.append(rec[1])
                mgr_checks.append(rec[2])
            else:
                explanations.append("")
                persons.append("")
                mgr_checks.append("")

        df_res["giai_thich"] = explanations
        df_res["phu_trach"] = persons
        df_res["quan_ly_check"] = mgr_checks
        return df_res

    def determine_next_archive_sheet_name(
        self, sheet_names: list[str], base_name: str = "PLM_old"
    ) -> str:
        """Determine sequential archival sheet name: PLM_old, PLM_old_1, PLM_old_2..."""
        if base_name not in sheet_names:
            return base_name

        idx = 1
        while f"{base_name}_{idx}" in sheet_names:
            idx += 1
        return f"{base_name}_{idx}"

    def extract_existing_plm_records(self, ws: Worksheet) -> pd.DataFrame:
        """Read historical annotations and part codes from existing Sheet 'PLM'.

        Reads:
        - Col C (3): Item ID / Part Code
        - Col O (15): Explanation (giai_thich)
        - Col P (16): Person in charge (phu_trach)
        - Col Q (17): Manager check (quan_ly_check)
        """
        records: list[dict[str, Any]] = []
        for row_vals in ws.iter_rows(min_row=2, max_col=17, values_only=True):
            val_c = row_vals[2] if len(row_vals) >= 3 else None
            if val_c is not None:
                s_val = str(val_c).strip()
                if s_val and s_val.lower() not in ("nan", "none"):
                    exp_val = (row_vals[14] if len(row_vals) >= 15 else None) or ""
                    pic_val = (row_vals[15] if len(row_vals) >= 16 else None) or ""
                    mgr_val = (row_vals[16] if len(row_vals) >= 17 else None) or ""
                    records.append(
                        {
                            "item_id": s_val,
                            "giai_thich": str(exp_val).strip()
                            if str(exp_val).lower() not in ("nan", "none")
                            else "",
                            "phu_trach": str(pic_val).strip()
                            if str(pic_val).lower() not in ("nan", "none")
                            else "",
                            "quan_ly_check": str(mgr_val).strip()
                            if str(mgr_val).lower() not in ("nan", "none")
                            else "",
                        }
                    )
        return pd.DataFrame(records)

    def archive_superseded_file(
        self,
        file_to_archive: str | Path,
        archive_dir: str | Path,
    ) -> Path:
        """Safely move a superseded file into the archive directory."""
        src = Path(file_to_archive)
        if not src.exists():
            raise FileNotFoundError(f"Source file not found: {src}")

        dest_dir = Path(archive_dir)
        dest_dir.mkdir(parents=True, exist_ok=True)

        dest = dest_dir / src.name
        if dest.exists() and dest.resolve() != src.resolve():
            # Generate unique timestamped filename if collision
            stem = src.stem
            ext = src.suffix
            timestamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
            dest = dest_dir / f"{stem}_{timestamp}{ext}"

        shutil.move(str(src), str(dest))
        return dest

    def update_workbook_with_inheritance(
        self,
        workbook_path: str | Path,
        new_plm_data: pd.DataFrame | str | Path | Any,
        archive_dir: str | Path | None = None,
        source_raw_file: str | Path | None = None,
    ) -> InheritanceSummary:
        """Perform full multi-version update on form_ssbom workbook.

        Steps:
        1. Open workbook, access Sheet 'PLM'.
        2. Extract existing records (Col C, O, P, Q).
        3. Determine archival sheet name: 'PLM_old' or 'PLM_old_<N>'.
        4. Copy current Sheet 'PLM' to archival sheet preserving cells and formulas.
        5. Normalize new_plm_data (parse file or DataFrame).
        6. Run match_index_mix to migrate human annotations.
        7. Overwrite Sheet 'PLM' rows 2+ with new data + inherited annotations.
        8. Populate formula network for Col R (=IF(C{r}="","",C{r})) and Col S (=IF(E{r}="","",E{r})).
        9. Clear any old rows beyond new data length to avoid ghost data.
        10. Save workbook.
        11. Move superseded raw files to capnhat\\old\\ if requested.
        12. Refresh Pivot Tables via win32com (with graceful headless fallback).
        """
        wb_path = Path(workbook_path)
        if not wb_path.exists():
            raise FileNotFoundError(f"Workbook not found: {wb_path}")

        # Normalize new PLM data
        if isinstance(new_plm_data, (str, Path)):
            if source_raw_file is None:
                source_raw_file = Path(new_plm_data)
            try:
                from src.core.tree_parser import parse_plm_excel
                tree = parse_plm_excel(new_plm_data)
                df_new_plm = tree.to_dataframe()
            except Exception as parse_err:
                logger.warning("parse_plm_excel failed (%s), falling back to pd.read_excel", parse_err)
                df_raw = pd.read_excel(new_plm_data)
                from src.core.tc24_roundtrip import filter_tc24_removed_dataframe
                from src.core.tree_parser import PLMTreeParser

                df_raw, _ = filter_tc24_removed_dataframe(new_plm_data, df_raw)
                if "item_id" not in df_raw.columns and not df_raw.empty:
                    df_parsed = PLMTreeParser().parse_dataframe(df_raw).to_dataframe()
                    df_new_plm = df_parsed if not df_parsed.empty else df_raw
                else:
                    df_new_plm = df_raw
        elif hasattr(new_plm_data, "to_dataframe"):
            df_new_plm = new_plm_data.to_dataframe()
        elif isinstance(new_plm_data, pd.DataFrame):
            df_new_plm = new_plm_data.copy()
        elif isinstance(new_plm_data, list):
            df_new_plm = pd.DataFrame(new_plm_data)
        else:
            df_new_plm = pd.DataFrame()

        if df_new_plm is None or df_new_plm.empty:
            raise ValueError(
                f"Dữ liệu PLM mới rỗng (0 dòng hợp lệ) từ '{source_raw_file or 'input'}'. "
                "Đã hủy cập nhật để bảo vệ sheet 'PLM' hiện có."
            )

        # Read-only pass: openpyxl is used only to READ (never saved) on the primary path.
        wb = openpyxl.load_workbook(wb_path, read_only=True)
        try:
            if "PLM" not in wb.sheetnames:
                raise ValueError(f"Sheet 'PLM' does not exist in target workbook: {wb_path}")
            ws_plm_probe = wb["PLM"]
            probe_rows = list(ws_plm_probe.iter_rows(min_row=2, max_row=3, min_col=14, max_col=14, values_only=True))
            n2_v = str((probe_rows[0][0] if len(probe_rows) >= 1 and probe_rows[0] else "") or "").strip().upper()
            n3_v = str((probe_rows[1][0] if len(probe_rows) >= 2 and probe_rows[1] else "") or "").strip().upper()
            preserve_reverse_vlookup = n2_v.startswith("=VLOOKUP(") or n3_v.startswith("=VLOOKUP(")
            df_old = self.extract_existing_plm_records(ws_plm_probe)
            archive_sheet_name = self.determine_next_archive_sheet_name(wb.sheetnames, "PLM_old")
        finally:
            wb.close()

        df_inherited = self.match_index_mix(df_new_plm, df_old, key_column="item_id")

        rows, inherited_count, new_unannotated_count = self._build_plm_rows(
            df_inherited, preserve_reverse_vlookup=preserve_reverse_vlookup
        )
        if not rows or not any(r[2] is not None and str(r[2]).strip() != "" for r in rows):
            raise ValueError(
                f"Dữ liệu PLM mới rỗng (0 dòng hợp lệ) từ '{source_raw_file or 'input'}'. "
                "Đã hủy cập nhật để bảo vệ sheet 'PLM' hiện có."
            )

        target_archive_dir = Path(archive_dir) if archive_dir else (wb_path.parent / "capnhat" / "old")
        backup_workbook(wb_path, target_archive_dir)

        written_by_excel = excel_com_update_sheet(
            wb_path, "PLM", archive_sheet_name, rows, n_cols=19
        )
        if not written_by_excel:
            self._write_rows_openpyxl(wb_path, "PLM", archive_sheet_name, rows, n_cols=19)

        # File Archiving to capnhat\old\
        archived_files: list[Path] = []
        target_archive_dir.mkdir(parents=True, exist_ok=True)

        if source_raw_file:
            src_f = Path(source_raw_file)
            if src_f.exists() and src_f.resolve() != wb_path.resolve():
                archived_path = self.archive_superseded_file(src_f, target_archive_dir)
                archived_files.append(archived_path)

        if not written_by_excel:
            self.refresh_workbook_pivots(wb_path)
        self._sync_static_cttt_total_if_needed(wb_path, updated_source="PLM")

        return InheritanceSummary(
            total_new_parts=len(df_inherited),
            inherited_count=inherited_count,
            new_unannotated_count=new_unannotated_count,
            archived_sheet_name=archive_sheet_name,
            archived_files=archived_files,
            success=True,
            message=f"Migrated {inherited_count} annotations. Archived to '{archive_sheet_name}'.",
        )

    def update_r3_in_workbook(
        self,
        workbook_path: str | Path,
        new_r3_data: pd.DataFrame | str | Path | list[dict[str, Any]] | Any,
        archive_dir: str | Path | None = None,
        source_raw_file: str | Path | None = None,
    ) -> InheritanceSummary:
        """Perform full multi-version update on Sheet 'R3' of form_ssbom workbook.

        Steps:
        1. Open workbook, access or create Sheet 'R3'.
        2. Determine archival sheet name: 'R3_old' or 'R3_old_<N>'.
        3. Copy current Sheet 'R3' to archival sheet preserving cells and formulas.
        4. Normalize new_r3_data (parse file via ResilientR3Parser or DataFrame).
        5. Clear Sheet 'R3' data rows (rows 2+) and write new R3 records.
        6. Set helper columns T (Material) and U (Quantity) for PivotTable compatibility.
        7. Save workbook.
        8. Move superseded raw files to capnhat\\old\\ if requested.
        9. Refresh Pivot Tables via win32com (with graceful headless fallback).
        """
        wb_path = Path(workbook_path)
        if not wb_path.exists():
            raise FileNotFoundError(f"Workbook not found: {wb_path}")

        # Resolve raw file and DataFrame
        if isinstance(new_r3_data, (str, Path)):
            if source_raw_file is None:
                source_raw_file = Path(new_r3_data)
            try:
                from src.automation.sap.parser import ResilientR3Parser
                r3_parser = ResilientR3Parser()
                df_new = r3_parser.parse(new_r3_data)
            except Exception as e:
                logger.warning("ResilientR3Parser failed (%s), falling back to pd.read_excel/pd.read_csv", e)
                try:
                    df_new = pd.read_excel(new_r3_data)
                except Exception:
                    df_new = pd.read_csv(new_r3_data)
        elif isinstance(new_r3_data, pd.DataFrame):
            df_new = new_r3_data.copy()
        elif isinstance(new_r3_data, list):
            df_new = pd.DataFrame(new_r3_data)
        else:
            df_new = pd.DataFrame()

        wb = openpyxl.load_workbook(wb_path, read_only=True)
        try:
            archive_sheet_name = self.determine_next_archive_sheet_name(wb.sheetnames, "R3_old")
            is_legacy_cs12_r3 = (
                "R3" in wb.sheetnames
                and str(wb["R3"]["T11"].value or "").strip().upper() == "PART CODE"
            )
        finally:
            wb.close()

        # Fail-closed guard: never wipe existing R3 sheet if new R3 source has 0 parts
        if is_legacy_cs12_r3:
            r3_rows_17 = self._build_legacy_cs12_r3_rows(new_r3_data, df_new)
            r3_part_count = sum(
                1 for r in r3_rows_17[11:] if len(r) >= 5 and r[4] is not None and str(r[4]).strip() != ""
            )
            if r3_part_count == 0:
                return InheritanceSummary(
                    total_new_parts=0,
                    inherited_count=0,
                    new_unannotated_count=0,
                    archived_sheet_name="",
                    archived_files=[],
                    success=False,
                    message="Dữ liệu R3 mới rỗng (0 linh kiện) — đã hủy cập nhật để bảo vệ Sheet 'R3' hiện tại.",
                )
        else:
            if df_new.empty:
                return InheritanceSummary(
                    total_new_parts=0,
                    inherited_count=0,
                    new_unannotated_count=0,
                    archived_sheet_name="",
                    archived_files=[],
                    success=False,
                    message="Dữ liệu R3 mới rỗng (0 linh kiện) — đã hủy cập nhật để bảo vệ Sheet 'R3' hiện tại.",
                )
            r3_rows_17 = []
            r3_part_count = len(df_new)

        target_archive_dir = Path(archive_dir) if archive_dir else (wb_path.parent / "capnhat" / "old")
        backup_workbook(wb_path, target_archive_dir)

        if is_legacy_cs12_r3:
            written_by_excel = self._excel_com_update_legacy_r3(
                wb_path, archive_sheet_name, r3_rows_17, raw_r3_path=Path(source_raw_file) if source_raw_file else None
            )
            if not written_by_excel:
                self._openpyxl_update_legacy_r3(wb_path, archive_sheet_name, r3_rows_17)
        else:
            rows = self._build_r3_rows(df_new)
            written_by_excel = excel_com_update_sheet(
                wb_path, "R3", archive_sheet_name, rows, n_cols=21, headers=self.R3_HEADERS
            )
            if not written_by_excel:
                self._write_rows_openpyxl(
                    wb_path, "R3", archive_sheet_name, rows, n_cols=21, headers=self.R3_HEADERS
                )

        # Archive superseded raw file to capnhat\old\
        archived_files: list[Path] = []
        target_archive_dir.mkdir(parents=True, exist_ok=True)

        if source_raw_file:
            src_f = Path(source_raw_file)
            if src_f.exists() and src_f.resolve() != wb_path.resolve():
                archived_path = self.archive_superseded_file(src_f, target_archive_dir)
                archived_files.append(archived_path)

        if not written_by_excel:
            self.refresh_workbook_pivots(wb_path)
        self._sync_static_cttt_total_if_needed(wb_path, updated_source="R3")

        return InheritanceSummary(
            total_new_parts=r3_part_count,
            inherited_count=r3_part_count,
            new_unannotated_count=0,
            archived_sheet_name=archive_sheet_name,
            archived_files=archived_files,
            success=True,
            message=f"Đã cập nhật Sheet 'R3' với {r3_part_count} linh kiện. Lưu trữ bản cũ thành '{archive_sheet_name}'.",
        )

    @staticmethod
    def _build_legacy_cs12_r3_rows(
        new_r3_data: Any,
        df_new: pd.DataFrame,
    ) -> list[list[Any]]:
        """Build 17-column CS12 layout (`A1:Q<lr>`) for `form_ssbom.xlsm` R3 sheet."""
        from src.reporting.form_ssbom_builder import (
            coerce_excel_general_value,
            parse_raw_r3_to_cs12_17cols,
        )

        if isinstance(new_r3_data, (str, Path)):
            parsed = parse_raw_r3_to_cs12_17cols(Path(new_r3_data))
            if parsed:
                return parsed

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
        for _, rd in df_new.reset_index(drop=True).iterrows():
            comp = None
            for k in ("material", "part_code", "Component", "Component (Material)"):
                if k in rd and not pd.isna(rd[k]) and str(rd[k]).strip() != "":
                    comp = rd[k]
                    break
            if comp is None:
                continue
            lvl = rd.get("level", rd.get("Level", 1))
            desc = rd.get("description", rd.get("part_name", rd.get("Object Description", "")))
            qty = rd.get("quantity", rd.get("Component Quantity", 0))
            uom = rd.get("uom", rd.get("Unit of Measure", "PC"))
            rev = rd.get("revision", rd.get("rev_r3", rd.get("RevLev", "")))
            row17: list[Any] = [None] * 17
            row17[1] = coerce_excel_general_value(lvl)
            row17[4] = coerce_excel_general_value(comp)
            row17[6] = coerce_excel_general_value(rev)
            row17[7] = "" if pd.isna(desc) else str(desc)
            row17[9] = coerce_excel_general_value(qty)
            row17[10] = "PC" if pd.isna(uom) else str(uom)
            cs12_rows.append(row17)
        return cs12_rows

    @staticmethod
    def _excel_com_update_legacy_r3(
        wb_path: Path,
        archive_name: str,
        r3_rows_17: list[list[Any]],
        raw_r3_path: Path | None = None,
    ) -> bool:
        """Archive R3 -> R3_old and rebuild CS12 R3 + PivotTable3 via real Excel COM."""
        if os.environ.get("SSBOM_DISABLE_EXCEL_COM") == "1":
            return False
        try:
            import pythoncom
            import win32com.client
        except ImportError:
            return False

        pythoncom.CoInitialize()
        excel = None
        wb = None
        try:
            try:
                excel = start_private_excel()
            except Exception:
                return False

            excel.Visible = False
            excel.DisplayAlerts = False
            excel.ScreenUpdating = False
            try:
                excel.AutomationSecurity = _MSO_AUTOMATION_SECURITY_FORCE_DISABLE
            except Exception:
                pass

            try:
                wb = excel.Workbooks.Open(str(wb_path.resolve()), UpdateLinks=0, ReadOnly=False)
            except Exception:
                return False
            if wb.ReadOnly:
                raise PermissionError(f"File đang được mở bởi người khác hoặc chỉ đọc: {wb_path.name}")

            def sheet_names() -> list[str]:
                return [wb.Worksheets(i).Name for i in range(1, wb.Worksheets.Count + 1)]

            names = sheet_names()
            ws_r3 = wb.Worksheets("R3")
            ws_r3.Copy(pythoncom.Empty, wb.Worksheets(wb.Worksheets.Count))
            added = [n for n in sheet_names() if n not in names]
            if len(added) == 1:
                wb.Worksheets(added[0]).Name = archive_name

            if ws_r3.FilterMode:
                ws_r3.ShowAllData()

            clear_end = max(5000, len(r3_rows_17) + 5)
            ws_r3.Range(f"A1:Q{clear_end}").ClearContents()
            try:
                ws_r3.Range(f"W1:X{clear_end}").Delete(Shift=-4159)
            except Exception:
                pass

            if r3_rows_17:
                data = [tuple("" if v is None else v for v in r[:17]) for r in r3_rows_17]
                ws_r3.Range(f"A1:Q{len(data)}").Value = data

            r3_pivot_end = max(2520, len(r3_rows_17), 12)
            if r3_pivot_end > 2520:
                ws_r3.Range("T2520:U2520").AutoFill(
                    Destination=ws_r3.Range(f"T2520:U{r3_pivot_end}")
                )

            pc_r3 = wb.PivotCaches().Create(
                SourceType=1,
                SourceData=f"R3!R11C20:R{r3_pivot_end}C21",
                Version=6,
            )
            pt_r3 = pc_r3.CreatePivotTable(
                TableDestination="R3!R1C23",
                TableName="PivotTable3",
                DefaultVersion=6,
            )
            pf_code = pt_r3.PivotFields("PART CODE")
            pf_code.Orientation = 1
            pf_code.Position = 1
            pf_data = pt_r3.AddDataField(pt_r3.PivotFields("Q.TY"), "Count of Q.TY", -4112)
            pf_data.Function = -4157
            pf_data.Caption = "Sum of Q.TY"

            wb.RefreshAll()
            try:
                excel.CalculateUntilAsyncQueriesDone()
            except Exception:
                pass
            wb.Save()
            return True
        finally:
            if wb is not None:
                try:
                    wb.Close(SaveChanges=False)
                except Exception:
                    pass
            if excel is not None:
                try:
                    excel.Quit()
                except Exception:
                    pass
            if threading.current_thread() is not threading.main_thread():
                pythoncom.CoUninitialize()

    @staticmethod
    def _openpyxl_update_legacy_r3(
        wb_path: Path,
        archive_name: str,
        r3_rows_17: list[list[Any]],
    ) -> None:
        """Headless openpyxl fallback for updating CS12 R3 sheet while keeping T11:U formulas intact."""
        from src.reporting.excel_generator import ensure_valid_xlsm_file

        wb = load_workbook_preserving(wb_path)
        try:
            ws_r3 = wb["R3"]
            ws_arch = wb.create_sheet(title=archive_name)
            for (r_k, c_k), cell in ws_r3._cells.items():
                if cell.value is not None:
                    ws_arch.cell(row=r_k, column=c_k, value=cell.value)

            for (r_k, c_k), cell in list(ws_r3._cells.items()):
                if (1 <= c_k <= 17 or c_k in (23, 24)) and cell.value is not None:
                    cell.value = None

            r3_totals: dict[Any, float] = {}
            for r_idx, r17 in enumerate(r3_rows_17, start=1):
                for c_idx, val in enumerate(r17[:17], start=1):
                    if val is not None:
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

            # Extend helper formulas T2521:U<N> when CS12 R3 exceeds template 2520 rows
            if len(r3_rows_17) > 2520:
                for extra_r in range(2521, len(r3_rows_17) + 1):
                    ws_r3.cell(row=extra_r, column=20, value=f'=IF(E{extra_r}="","",E{extra_r})')
                    ws_r3.cell(row=extra_r, column=21, value=f'=IF(J{extra_r}="","",J{extra_r})')

            ws_r3.cell(row=1, column=23, value="Row Labels")
            ws_r3.cell(row=1, column=24, value="Sum of Q.TY")
            for p_idx, (k_code, q_sum) in enumerate(r3_totals.items(), start=2):
                ws_r3.cell(row=p_idx, column=23, value=k_code)
                ws_r3.cell(row=p_idx, column=24, value=int(q_sum) if q_sum.is_integer() else q_sum)

            wb.save(wb_path)
            ensure_valid_xlsm_file(wb_path)
        finally:
            wb.close()

    def refresh_workbook_pivots(self, workbook_path: str | Path) -> bool:
        """Trigger Pivot Cache refresh via win32com or Excel automation.

        Safely handles environments without Windows Excel GUI (e.g. headless/CI).
        """
        wb_resolved = Path(workbook_path).resolve()
        if not wb_resolved.exists():
            logger.error("Workbook does not exist: %s", wb_resolved)
            return False
        if os.environ.get("SSBOM_DISABLE_EXCEL_COM") == "1":
            return False

        pythoncom = None
        excel = None
        co_initialized = False
        try:
            try:
                import pythoncom

                pythoncom.CoInitialize()
                co_initialized = True
            except Exception:
                pass

            import win32com.client

            excel = start_private_excel()
            excel.DisplayAlerts = False
            excel.Visible = False

            wb = excel.Workbooks.Open(str(wb_resolved))
            wb.RefreshAll()
            wb.Save()
            wb.Close()
            excel.Quit()
            excel = None
            logger.info("Successfully refreshed Pivot Tables via win32com for %s", wb_resolved)
            return True
        except Exception as exc:
            logger.info(
                "win32com Pivot Table refresh skipped/unavailable in current environment: %s", exc
            )
            return False
        finally:
            if excel is not None:
                try:
                    excel.Quit()
                except Exception:
                    pass
            if co_initialized and pythoncom is not None and threading.current_thread() is not threading.main_thread():
                try:
                    pythoncom.CoUninitialize()
                except Exception:
                    pass


    @staticmethod
    def _sync_static_cttt_total_if_needed(wb_path: Path, updated_source: str = "BOTH") -> None:
        """Refresh static values in Sheet 'CTTT_Total' against active 'PLM' & 'R3' sheets.

        Only touches workbooks where 'CTTT_Total' stores static Python-evaluated values
        (e.g., generated by ExcelReportGenerator). Formula-based template workbooks
        (e.g., form_ssbom.xlsm) keep their native Excel formulas untouched.
        """
        if not wb_path.exists():
            return
        wb_probe = openpyxl.load_workbook(wb_path, read_only=True, data_only=False)
        try:
            if "CTTT_Total" not in wb_probe.sheetnames:
                return
            ws_p = wb_probe["CTTT_Total"]
            hdr_d = str(ws_p.cell(row=1, column=4).value or "").strip().upper()
            hdr_g = str(ws_p.cell(row=1, column=7).value or "").strip().upper()
            if hdr_d != "CHECK" or "PLM" not in hdr_g:
                return
            # Check if rows 2..3 use Excel formulas -> leave formulas untouched
            for r_chk in (2, 3):
                for c_chk in (3, 4, 5, 6, 7, 8):
                    v_chk = ws_p.cell(row=r_chk, column=c_chk).value
                    if isinstance(v_chk, str) and v_chk.startswith("="):
                        return
        finally:
            wb_probe.close()

        from openpyxl.styles import Alignment, Font, PatternFill
        from src.reporting.excel_generator import (
            COLOR_GREEN_FILL_HEX,
            COLOR_GREEN_FONT_HEX,
            COLOR_RED_FILL_HEX,
            COLOR_RED_FONT_HEX,
            ensure_valid_xlsm_file,
        )

        fill_green = PatternFill(start_color=COLOR_GREEN_FILL_HEX, end_color=COLOR_GREEN_FILL_HEX, fill_type="solid")
        font_green = Font(name="Calibri", size=10, bold=True, color=COLOR_GREEN_FONT_HEX)
        fill_red = PatternFill(start_color=COLOR_RED_FILL_HEX, end_color=COLOR_RED_FILL_HEX, fill_type="solid")
        font_red = Font(name="Calibri", size=10, bold=True, color=COLOR_RED_FONT_HEX)
        align_center = Alignment(horizontal="center", vertical="center")
        align_right = Alignment(horizontal="right", vertical="center")

        def _apply_style(cell: Any, st: str) -> None:
            if st == "OK":
                cell.fill = fill_green
                cell.font = font_green
            elif st == "NG" or st.startswith("#N/A"):
                cell.fill = fill_red
                cell.font = font_red

        wb = load_workbook_preserving(wb_path)
        try:
            ws_tot = wb["CTTT_Total"]
            plm_map = _extract_sheet_qty_map(wb["PLM"], code_col=3, qty_col=5) if "PLM" in wb.sheetnames else {}
            r3_map = _extract_sheet_qty_map(wb["R3"], code_col=2, qty_col=4) if "R3" in wb.sheetnames else {}
            has_plm_rows = "PLM" in wb.sheetnames and (len(plm_map) > 0 or updated_source in ("PLM", "BOTH"))
            has_r3_rows = "R3" in wb.sheetnames and (len(r3_map) > 0 or updated_source in ("R3", "BOTH"))

            last_part_row = 2
            for r in range(2, ws_tot.max_row + 1):
                raw_code = normalize_part_code_str(ws_tot.cell(row=r, column=1).value)
                if not raw_code or raw_code == "GRAND TOTAL":
                    continue
                last_part_row = r
                cttt_qty = parse_quantity(ws_tot.cell(row=r, column=2).value, default=0.0)

                if has_r3_rows:
                    if raw_code in r3_map:
                        r3_qty = r3_map[raw_code]
                        c_e = ws_tot.cell(row=r, column=5, value=r3_qty)
                        c_e.alignment = align_right
                        comp_r3 = "OK" if abs(cttt_qty - r3_qty) < 1e-6 else "NG"
                    else:
                        c_e = ws_tot.cell(row=r, column=5, value="#N/A")
                        c_e.alignment = align_center
                        _apply_style(c_e, "#N/A")
                        comp_r3 = "#N/A"
                    c_f = ws_tot.cell(row=r, column=6, value=comp_r3)
                    c_f.alignment = align_center
                    _apply_style(c_f, comp_r3)
                else:
                    comp_r3 = str(ws_tot.cell(row=r, column=6).value or "OK").strip().upper()

                if has_plm_rows:
                    if raw_code in plm_map:
                        plm_qty = plm_map[raw_code]
                        c_g = ws_tot.cell(row=r, column=7, value=plm_qty)
                        c_g.alignment = align_right
                        comp_plm = "OK" if abs(cttt_qty - plm_qty) < 1e-6 else "NG"
                    else:
                        c_g = ws_tot.cell(row=r, column=7, value="#N/A")
                        c_g.alignment = align_center
                        _apply_style(c_g, "#N/A")
                        comp_plm = "#N/A"
                    c_h = ws_tot.cell(row=r, column=8, value=comp_plm)
                    c_h.alignment = align_center
                    _apply_style(c_h, comp_plm)
                else:
                    comp_plm = str(ws_tot.cell(row=r, column=8).value or "").strip().upper()

                overall_chk = "OK" if (comp_r3 == "OK" and comp_plm in ("OK", "")) else "NG"
                c_d = ws_tot.cell(row=r, column=4, value=overall_chk)
                c_d.alignment = align_center
                _apply_style(c_d, overall_chk)

            ws_tot.auto_filter.ref = f"C1:K{max(last_part_row, 2)}"
            wb.save(wb_path)
            ensure_valid_xlsm_file(wb_path)
        finally:
            wb.close()
# Convenience module-level aliases
def _extract_sheet_qty_map(ws: Any, code_col: int, qty_col: int, min_row: int = 2) -> dict[str, float]:
    """Sum quantities per normalized part code from an active BOM worksheet (ignoring *_old sheets)."""
    totals: dict[str, float] = {}
    empty_streak = 0
    max_c = max(code_col, qty_col)
    for row in ws.iter_rows(min_row=min_row, max_col=max_c, values_only=True):
        if len(row) < max_c:
            empty_streak += 1
            if empty_streak >= 500:
                break
            continue
        raw_code = row[code_col - 1]
        if raw_code is None:
            empty_streak += 1
            if empty_streak >= 500:
                break
            continue
        from src.core.number_utils import normalize_part_code_str, parse_quantity

        code = normalize_part_code_str(raw_code)
        if not code or code.startswith("="):
            empty_streak += 1
            if empty_streak >= 500:
                break
            continue
        empty_streak = 0
        raw_qty = row[qty_col - 1]
        qty = parse_quantity(raw_qty, default=0.0)
        totals[code] = totals.get(code, 0.0) + qty
    return totals


def match_index_mix(
    df_new: pd.DataFrame,
    df_old: pd.DataFrame,
    key_column: str = "item_id",
) -> pd.DataFrame:
    """Convenience functional interface for ham_match_index_mix."""
    return InheritanceEngine.match_index_mix(df_new, df_old, key_column=key_column)


def update_workbook_with_inheritance(
    workbook_path: str | Path,
    new_plm_data: pd.DataFrame | str | Path | Any,
    archive_dir: str | Path | None = None,
    source_raw_file: str | Path | None = None,
) -> InheritanceSummary:
    """Convenience functional interface for workbook inheritance update."""
    engine = InheritanceEngine()
    return engine.update_workbook_with_inheritance(
        workbook_path=workbook_path,
        new_plm_data=new_plm_data,
        archive_dir=archive_dir,
        source_raw_file=source_raw_file,
    )


def update_plm_in_workbook(
    workbook_path: str | Path,
    new_plm_data: pd.DataFrame | str | Path | Any,
    archive_dir: str | Path | None = None,
    source_raw_file: str | Path | None = None,
) -> InheritanceSummary:
    """Alias for update_workbook_with_inheritance."""
    engine = InheritanceEngine()
    return engine.update_workbook_with_inheritance(
        workbook_path=workbook_path,
        new_plm_data=new_plm_data,
        archive_dir=archive_dir,
        source_raw_file=source_raw_file,
    )


def update_r3_in_workbook(
    workbook_path: str | Path,
    new_r3_data: pd.DataFrame | str | Path | list[dict[str, Any]] | Any,
    archive_dir: str | Path | None = None,
    source_raw_file: str | Path | None = None,
) -> InheritanceSummary:
    """Convenience functional interface for Sheet 'R3' update."""
    engine = InheritanceEngine()
    return engine.update_r3_in_workbook(
        workbook_path=workbook_path,
        new_r3_data=new_r3_data,
        archive_dir=archive_dir,
        source_raw_file=source_raw_file,
    )


def refresh_workbook_pivots(workbook_path: str | Path) -> bool:
    """Convenience functional interface for Pivot Table refresh."""
    engine = InheritanceEngine()
    return engine.refresh_workbook_pivots(workbook_path)


def _excel_com_filter_discrepancies(wb_path: Path) -> dict[str, int] | None:
    """Apply discrepancy AutoFilters via real Excel COM (preserving PivotTables, shapes, and buttons).

    Returns counts dict when Excel COM succeeds, or None when COM is disabled/unavailable.
    """
    if os.environ.get("SSBOM_DISABLE_EXCEL_COM") == "1":
        return None
    try:
        import pythoncom
        import win32com.client
    except ImportError:
        return None

    pythoncom.CoInitialize()
    excel = None
    wb = None
    try:
        try:
            excel = start_private_excel()
        except Exception:
            return None

        excel.Visible = False
        excel.DisplayAlerts = False
        excel.ScreenUpdating = False
        try:
            excel.AutomationSecurity = _MSO_AUTOMATION_SECURITY_FORCE_DISABLE
        except Exception:
            pass

        try:
            wb = excel.Workbooks.Open(str(wb_path.resolve()), UpdateLinks=0, ReadOnly=False)
        except Exception:
            return None
        if wb.ReadOnly:
            return None

        counts = {"CTTT": 0, "PLM": 0, "CTTT_Total": 0}
        names = [wb.Worksheets(i).Name for i in range(1, wb.Worksheets.Count + 1)]

        try:
            wb.RefreshAll()
            excel.CalculateUntilAsyncQueriesDone()
            excel.Calculate()
        except Exception:
            pass

        # 1. Sheet CTTT (Check header on Row 2 or Row 1)
        if "CTTT" in names:
            ws_cttt = wb.Worksheets("CTTT")
            try:
                if ws_cttt.FilterMode:
                    ws_cttt.ShowAllData()
                if ws_cttt.AutoFilterMode:
                    ws_cttt.AutoFilterMode = False
            except Exception:
                pass
            hdr_r2 = str(ws_cttt.Cells(2, 18).Text or "").strip().upper()
            hdr_r1 = str(ws_cttt.Cells(1, 18).Text or "").strip().upper()
            hdr_row = 2 if hdr_r2 in ("CHECK", "TRẠNG THÁI", "STATUS") else (1 if hdr_r1 in ("CHECK", "TRẠNG THÁI", "STATUS") else 0)
            if hdr_row > 0:
                data_start = hdr_row + 1
                lr_c = max(ws_cttt.Cells(ws_cttt.Rows.Count, 3).End(-4162).Row, data_start)  # xlUp = -4162
                ws_cttt.Range(f"$A${hdr_row}:$R${max(lr_c, 5000 if lr_c > 100 else lr_c)}").AutoFilter(
                    Field=18, Criteria1="=NG*", Operator=2, Criteria2="=#N/A"
                )
                vals = ws_cttt.Range(f"C{data_start}:R{lr_c}").Value
                if vals:
                    rows_seq = vals if (isinstance(vals, tuple) and vals and isinstance(vals[0], tuple)) else (vals,)
                    for r_tup in rows_seq:
                        if r_tup and len(r_tup) >= 16 and r_tup[0] and str(r_tup[15] or "").strip().upper() not in ("", "OK"):
                            counts["CTTT"] += 1

        # 2. Sheet PLM (active 'PLM' only, never 'PLM_old*')
        if "PLM" in names:
            ws_plm = wb.Worksheets("PLM")
            try:
                if ws_plm.FilterMode:
                    ws_plm.ShowAllData()
                if ws_plm.AutoFilterMode:
                    ws_plm.AutoFilterMode = False
            except Exception:
                pass
            lr_p = max(ws_plm.Cells(ws_plm.Rows.Count, 3).End(-4162).Row, 2)
            last_col_p = min(max(ws_plm.Cells(1, ws_plm.Columns.Count).End(-4159).Column, 14), 19)  # xlToLeft = -4159
            col_p_let = openpyxl.utils.get_column_letter(last_col_p)
            hdr_n = str(ws_plm.Cells(1, 14).Text or "").strip().upper()
            if "CHECK" in hdr_n or "REVERSE" in hdr_n:
                ws_plm.Range(f"$A$1:${col_p_let}${lr_p}").AutoFilter(
                    Field=14, Criteria1="=*NG*", Operator=2, Criteria2="=#N/A"
                )
            else:
                ws_plm.Range(f"$A$1:${col_p_let}${lr_p}").AutoFilter(
                    Field=14, Criteria1="=#N/A", Operator=2, Criteria2="=*NG*"
                )
            vals_p = ws_plm.Range(f"C2:N{lr_p}").Value
            if vals_p:
                rows_seq = vals_p if (isinstance(vals_p, tuple) and vals_p and isinstance(vals_p[0], tuple)) else (vals_p,)
                for r_tup in rows_seq:
                    if r_tup and len(r_tup) >= 12 and r_tup[0]:
                        raw_n = r_tup[11]
                        st_p = "#N/A" if isinstance(raw_n, int) and raw_n < 0 else str(raw_n or "").strip().upper()
                        if "#N/A" in st_p or "NG" in st_p or "THIẾU" in st_p:
                            counts["PLM"] += 1

        # 3. Sheet CTTT_Total (AutoFilter C1:K<lr> up to Col K 'Giải thích sai khác SL CTTT/R3/PLM')
        if "CTTT_Total" in names:
            ws_tot = wb.Worksheets("CTTT_Total")
            try:
                if ws_tot.FilterMode:
                    ws_tot.ShowAllData()
                if ws_tot.AutoFilterMode:
                    ws_tot.AutoFilterMode = False
            except Exception:
                pass
            lr_a = ws_tot.Cells(ws_tot.Rows.Count, 1).End(-4162).Row
            lr_c = ws_tot.Cells(ws_tot.Rows.Count, 3).End(-4162).Row
            lr_tot = max(lr_a, lr_c, 2)
            hdr_d = str(ws_tot.Cells(1, 4).Text or "").strip().upper()
            filter_field = 2 if hdr_d == "CHECK" else 4  # Relative to C1:K -> D is Field 2, F is Field 4
            ws_tot.Range(f"$C$1:$K${max(lr_tot, 2)}").AutoFilter(
                Field=filter_field, Criteria1="=NG", Operator=2, Criteria2="=#N/A"
            )
            if lr_a >= 2:
                check_col_idx = 4 if hdr_d == "CHECK" else 6
                # Single bulk COM Range.Value read instead of O(N) per-cell .Text IPC calls
                end_col_let = openpyxl.utils.get_column_letter(check_col_idx)
                tot_vals = ws_tot.Range(f"A2:{end_col_let}{lr_a}").Value
                if tot_vals:
                    tot_seq = (
                        tot_vals
                        if (isinstance(tot_vals, tuple) and tot_vals and isinstance(tot_vals[0], tuple))
                        else (tot_vals,)
                    )
                    chk_offset = check_col_idx - 1
                    for r_tup in tot_seq:
                        if not r_tup or len(r_tup) <= chk_offset:
                            continue
                        p_txt = str(r_tup[0] or "").strip().upper()
                        if not p_txt or p_txt in ("GRAND TOTAL", "(BLANK)"):
                            continue
                        raw_chk = r_tup[chk_offset]
                        chk_txt = "#N/A" if isinstance(raw_chk, int) and raw_chk < 0 else str(raw_chk or "").strip().upper()
                        if chk_txt != "OK":
                            counts["CTTT_Total"] += 1

        wb.Save()
        return counts
    finally:
        if wb is not None:
            try:
                wb.Close(SaveChanges=False)
            except Exception:
                pass
        if excel is not None:
            try:
                excel.Quit()
            except Exception:
                pass
        if threading.current_thread() is not threading.main_thread():
            pythoncom.CoUninitialize()


def filter_discrepancies_in_workbook(workbook_path: str | Path) -> dict[str, int]:
    """Apply discrepancy filter on form_ssbom workbook matching upgraded Locdl_focus.

    Hides 'OK' and blank template rows while keeping any 'NG' or '#N/A' rows visible:
    - Sheet 'CTTT': Col Check != 'OK'
    - Sheet 'PLM': Active sheet 'PLM' Reverse Check != 'OK'
    - Sheet 'CTTT_Total': AutoFilter C1:K<last_row>, visible whenever R3 OR PLM != 'OK'
    """
    wb_path = Path(workbook_path)
    if not wb_path.exists():
        raise FileNotFoundError(f"Workbook not found: {wb_path}")

    com_counts = _excel_com_filter_discrepancies(wb_path)
    if com_counts is not None:
        return com_counts

    from src.reporting.excel_generator import ensure_valid_xlsm_file

    wb = load_workbook_preserving(wb_path)
    wb_val = openpyxl.load_workbook(wb_path, data_only=True, read_only=True)
    counts = {"CTTT": 0, "PLM": 0, "CTTT_Total": 0}

    def _read_cached_rows(sheet_name: str, max_cols: int = 20, max_empty_streak: int = 500) -> list[tuple[Any, ...]]:
        """Stream cached values once in O(N) without O(N^2) ReadOnlyWorksheet.cell() lookups."""
        if sheet_name not in wb_val.sheetnames:
            return []
        rows_out: list[tuple[Any, ...]] = []
        streak = 0
        for row_vals in wb_val[sheet_name].iter_rows(min_row=1, max_col=max_cols, values_only=True):
            rows_out.append(row_vals)
            if any(v is not None and str(v).strip() != "" for v in row_vals[:6]):
                streak = 0
            else:
                streak += 1
                if streak >= max_empty_streak:
                    break
        return rows_out

    def _cell_str(ws_f: Any, cached_rows: list[tuple[Any, ...]], r_idx: int, c_idx: int) -> str:
        if r_idx - 1 < len(cached_rows):
            r_tup = cached_rows[r_idx - 1]
            if c_idx - 1 < len(r_tup) and r_tup[c_idx - 1] is not None:
                s = str(r_tup[c_idx - 1]).strip()
                if not s.startswith("="):
                    return s
        val_raw = ws_f.cell(row=r_idx, column=c_idx).value
        if val_raw is None:
            return ""
        s_raw = str(val_raw).strip()
        return "" if s_raw.startswith("=") else s_raw

    try:
        # 1. Sheet CTTT (headers may reside on Row 1 or Row 2)
        if "CTTT" in wb.sheetnames:
            ws = wb["CTTT"]
            cached_cttt = _read_cached_rows("CTTT", max_cols=20)
            status_col = 18
            data_start = 3
            found_hdr = False
            for hdr_row in (2, 1):
                for c in range(1, min(ws.max_column + 1, 25)):
                    val = str(ws.cell(row=hdr_row, column=c).value or "").strip().upper()
                    if val in ("CHECK", "TRẠNG THÁI", "STATUS"):
                        status_col = c
                        data_start = hdr_row + 1
                        found_hdr = True
                        break
                if found_hdr:
                    break

            scan_limit = min(ws.max_row, max(len(cached_cttt) + 50, 5000))
            empty_streak = 0
            for r in range(data_start, scan_limit + 1):
                p_code = _cell_str(ws, cached_cttt, r, 3) or _cell_str(ws, cached_cttt, r, 1)
                if not p_code:
                    if ws.cell(row=r, column=status_col).value is not None:
                        ws.row_dimensions[r].hidden = True
                    empty_streak += 1
                    if empty_streak >= 2000:
                        break
                    continue
                empty_streak = 0
                val = _cell_str(ws, cached_cttt, r, status_col).upper()
                if val == "OK":
                    ws.row_dimensions[r].hidden = True
                elif val in ("NG", "#N/A", "DIFF") or "NG" in val or "#N/A" in val:
                    ws.row_dimensions[r].hidden = False
                    counts["CTTT"] += 1

        # 2. Sheet PLM (active 'PLM' only, never 'PLM_old*')
        if "PLM" in wb.sheetnames:
            ws = wb["PLM"]
            cached_plm = _read_cached_rows("PLM", max_cols=16)
            status_col = 14
            for c in range(1, min(ws.max_column + 1, 20)):
                val = str(ws.cell(row=1, column=c).value or "").strip().upper()
                if any(k in val for k in ["CHECK", "REVERSE", "THIẾU"]):
                    status_col = c
                    break
            scan_limit_plm = min(ws.max_row, max(len(cached_plm) + 50, 500))
            empty_streak = 0
            for r in range(2, scan_limit_plm + 1):
                p_code = _cell_str(ws, cached_plm, r, 3)
                if not p_code:
                    empty_streak += 1
                    if empty_streak >= 500:
                        break
                    continue
                empty_streak = 0
                val = _cell_str(ws, cached_plm, r, status_col).upper()
                if val == "OK":
                    ws.row_dimensions[r].hidden = True
                elif "#N/A" in val or "NG" in val or "THIẾU" in val:
                    ws.row_dimensions[r].hidden = False
                    counts["PLM"] += 1

        # 3. Sheet CTTT_Total (11-column A..K layout comparing CTTT vs R3 AND active PLM)
        if "CTTT_Total" in wb.sheetnames:
            ws = wb["CTTT_Total"]
            cached_tot = _read_cached_rows("CTTT_Total", max_cols=12, max_empty_streak=2005)
            plm_map = _extract_sheet_qty_map(wb_val["PLM"], code_col=3, qty_col=5) if "PLM" in wb_val.sheetnames else {}
            if "R3" in wb_val.sheetnames:
                is_cs12_r3 = "R3" in wb.sheetnames and str(wb["R3"].cell(row=11, column=20).value or "").strip().upper() == "PART CODE"
                r3_map = (
                    _extract_sheet_qty_map(wb_val["R3"], code_col=5, qty_col=10, min_row=12)
                    if is_cs12_r3
                    else _extract_sheet_qty_map(wb_val["R3"], code_col=2, qty_col=4, min_row=2)
                )
            else:
                r3_map = {}
            has_plm_sheet = "PLM" in wb_val.sheetnames and len(plm_map) > 0
            has_r3_sheet = "R3" in wb_val.sheetnames and len(r3_map) > 0

            check_col: int | None = None
            r3_status_col: int | None = None
            plm_status_col: int | None = None
            for c in range(1, min(ws.max_column + 1, 15)):
                hdr = str(ws.cell(row=1, column=c).value or "").strip().upper()
                if hdr in ("CHECK", "TRẠNG THÁI", "STATUS") and check_col is None:
                    check_col = c
                elif hdr in ("KQ SS R3", "SO SÁNH SL R3 (COMPARE)"):
                    r3_status_col = c
                elif hdr == "KQ SS PLM":
                    plm_status_col = c
            if check_col is None:
                check_col = 4 if plm_status_col is not None else 6

            last_part_row = 2
            scan_limit_tot = min(ws.max_row, max(len(cached_tot) + 50, 2005))
            for r in range(2, scan_limit_tot + 1):
                part_code = _cell_str(ws, cached_tot, r, 1).strip()
                norm_code = normalize_part_code_str(part_code)
                if not norm_code:
                    if r >= 3 and ws.cell(row=r, column=3).value is not None:
                        ws.row_dimensions[r].hidden = True
                    continue
                if norm_code in ("GRAND TOTAL", "(BLANK)"):
                    last_part_row = max(last_part_row, r)
                    continue

                last_part_row = max(last_part_row, r)
                qty_str = _cell_str(ws, cached_tot, r, 2) or _cell_str(ws, cached_tot, r, 3)
                cttt_qty = parse_quantity(qty_str, default=0.0) if qty_str else 0.0

                chk_val = _cell_str(ws, cached_tot, r, check_col).upper() if check_col else ""
                r3_val = _cell_str(ws, cached_tot, r, r3_status_col).upper() if r3_status_col else ""
                plm_val = _cell_str(ws, cached_tot, r, plm_status_col).upper() if plm_status_col else ""

                # Dynamic fallback for uncached formula rows
                if not r3_val and r3_status_col and has_r3_sheet:
                    r3_val = ("OK" if abs(cttt_qty - r3_map[norm_code]) < 1e-6 else "NG") if norm_code in r3_map else "#N/A"
                if not plm_val and plm_status_col and has_plm_sheet:
                    plm_val = ("OK" if abs(cttt_qty - plm_map[norm_code]) < 1e-6 else "NG") if norm_code in plm_map else "#N/A"
                if not chk_val and (r3_val or plm_val):
                    chk_val = "OK" if (r3_val in ("", "OK") and plm_val in ("", "OK")) else "NG"

                is_ok = (
                    chk_val == "OK"
                    and r3_val in ("", "OK")
                    and plm_val in ("", "OK")
                )
                if is_ok:
                    ws.row_dimensions[r].hidden = True
                else:
                    ws.row_dimensions[r].hidden = False
                    counts["CTTT_Total"] += 1

            af_end_row = max(last_part_row, 2000 if ws.max_row >= 2000 else last_part_row, 2)
            ws.auto_filter.ref = f"C1:K{af_end_row}"
        wb.save(wb_path)
        ensure_valid_xlsm_file(wb_path)
    finally:
        wb_val.close()
        wb.close()
    return counts


def unhide_all_rows_in_workbook(workbook_path: str | Path) -> None:
    """Unhide all rows across all sheets in workbook."""
    wb_path = Path(workbook_path)
    if not wb_path.exists():
        return
    from src.reporting.excel_generator import ensure_valid_xlsm_file

    wb = load_workbook_preserving(wb_path)
    try:
        for ws in wb.worksheets:
            for rd in ws.row_dimensions.values():
                rd.hidden = False
        wb.save(wb_path)
        ensure_valid_xlsm_file(wb_path)
    finally:
        wb.close()
