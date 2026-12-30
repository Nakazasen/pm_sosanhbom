"""Comprehensive regression tests for the full-codebase audit fixes & Tier-1 refactoring.

Covers:
- P0/P1 domain accuracy fixes (number_utils, MSI, Rev List, CTTT_Total, InheritanceEngine,
  ModelPruner, BOMFilterManager, MachineDictService, ResilientR3Parser, member_workbook_parser,
  standardizer, form_ssbom_builder, bom_source_undo).
- P0/P1 concurrency, resource leak & performance fixes (detach_running_qthread,
  DualWriteSqliteMixin thread safety, _REPORT_CACHE LRU cap, ThemeManager icon cache,
  QTableWidget sort indicator preservation).
- Backward-compatible modular re-exports after Tier-1 refactoring.
"""

from __future__ import annotations

from concurrent.futures import ThreadPoolExecutor
from pathlib import Path
import threading
import time

import openpyxl
import pandas as pd
import pytest
from PyQt6.QtCore import QCoreApplication, QSize, QThread

from src.automation.sap.parser import ResilientR3Parser
from src.core.bom_filter_manager import BOMFilterManager
from src.core.cttt_total_analyzer import analyze_bom_cttt_total
from src.core.excel_com import ExcelComSession, coerce_excel_general_value, rgb_to_excel_bgr
from src.core.inheritance_engine import InheritanceEngine, filter_discrepancies_in_workbook
from src.core.member_database import MemberDatabaseManager
from src.core.member_workbook_parser import (
    discover_member_workbooks,
    parse_cttt_rows_from_grid,
)
from src.core.model_pruner import ModelPruner, normalize_model_name
from src.core.models import BOMNode, ModelRule
from src.core.msi_engine import FixSerialMaster, MSIEngine, evaluate_msi_branch
from src.core.number_utils import normalize_part_code_str, parse_quantity
from src.core.reconciliation import _extract_r3_summary, _to_float, reconcile_single_row
from src.core.rev_list_comparator import (
    _MACHINE_COL_RE,
    _MACHINE_EXTRACT_RE,
    _rev_max,
    compare_r3_vs_rev_list,
    inject_rev_list_sheet_into_bom,
)
from src.core.tree_parser import PLMTreeParser, _parse_float_qty
from src.gui.async_scan import _DETACHED_QTHREADS, detach_running_qthread
from src.gui.cttt_total_quick_view_dialog import (
    _REPORT_CACHE,
    _REPORT_CACHE_MAX_SIZE,
    _report_cache_put,
)
from src.gui.styles.theme_manager import get_theme_manager
from src.reporting.excel_generator import ExcelReportGenerator, _safe_float
from src.reporting.form_ssbom_builder import (
    FormSsbomBatchSession,
    FormSsbomTemplateBuilder,
    parse_raw_r3_to_cs12_17cols,
)
from src.services.machine_dict_service import MachineDictService


class TestDomainAccuracyFixes:
    """Verify every P0/P1 domain accuracy fix from the full-codebase audit."""

    def test_p0_1_quantity_parsing_unified_across_all_parsers(self) -> None:
        assert parse_quantity("1,000") == 1000.0
        assert parse_quantity("1,000.00") == 1000.0
        assert parse_quantity("1,250.50") == 1250.5
        assert parse_quantity("1.250,50") == 1250.5
        assert parse_quantity("0,5") == 0.5
        assert parse_quantity("1,5") == 1.5
        assert parse_quantity("1.000") == 1.0
        assert parse_quantity("100-") == -100.0
        assert parse_quantity("inf") == 0.0
        assert parse_quantity(float("nan")) == 0.0
        assert parse_quantity(float("inf")) == 0.0

        # Parity across all callers
        assert _to_float("1,000") == 1000.0
        assert _to_float("1,000.00") == 1000.0
        assert _to_float("inf") == 0.0
        assert _safe_float("1,000") == 1000.0
        assert _parse_float_qty("1,000") == 1000.0
        assert _parse_float_qty(float("nan"), default=1.0) == 1.0

        s = ResilientR3Parser._clean_numeric_quantities(pd.Series(["1,000", "1.250,50", "0,5", "100-"]))
        assert list(s) == [1000.0, 1250.5, 0.5, -100.0]

        # Must never raise ValueError on parsed inf
        res = reconcile_single_row(_to_float("inf"), 1.0, 1.0, "01", "01")
        assert res["overall_check"] == "NG"

        # Float part code normalization strips '.0'
        assert normalize_part_code_str(36222250.0) == "36222250"
        assert normalize_part_code_str("36222250.0") == "36222250"
        assert normalize_part_code_str(float("nan")) == ""

    def test_p0_2_msi_evaluate_table_populates_all_15_excel_columns_and_branch7_red(self) -> None:
        master = FixSerialMaster()
        master.add_subunit("302XC93010", "1HN", "SERVICE_NOTE")
        engine = MSIEngine(master=master)
        df_in = pd.DataFrame([
            {
                "MÃ LK BARCODE": "302XC45010",
                "MÃ UNIT": "302XC93010",
                "TÊN UNIT": "LSU UNIT",
                "3 KÝ TỰ MSI": "1hn",  # P1-8 lowercase matches uppercase master
                "SERVICE": "-",        # Branch 7: master has SERVICE_NOTE, member has '-'
                "TRANG CTTT": "12",
                "ĐIỆN ÁP": "220V",
                "LOẠI LABEL": "7980",
                "TÊN PHỤ TRÁCH": "Vinh",
            }
        ])
        df_eval = engine.evaluate_table(df_in, plm_part_codes=["302XC93010"])
        assert df_eval.iloc[0]["KẾT QUẢ"] == "OK"
        assert df_eval.iloc[0]["BRANCH"] == 7
        assert "E" in df_eval.iloc[0]["highlight_red"]

        gen = ExcelReportGenerator()
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "MSI_7980_7990"
        gen._build_sheet_msi(ws, df_eval)

        assert ws.cell(row=2, column=1).value == "302XC45010"
        assert ws.cell(row=2, column=2).value == "302XC93010"
        assert ws.cell(row=2, column=3).value == "LSU UNIT"
        assert ws.cell(row=2, column=4).value == "1hn"
        assert ws.cell(row=2, column=5).value == "-"
        assert ws.cell(row=2, column=7).value == "12"
        assert ws.cell(row=2, column=8).value == "220V"
        assert ws.cell(row=2, column=9).value == "7980"
        assert ws.cell(row=2, column=10).value == "Vinh"
        assert ws.cell(row=2, column=11).value == "OK"
        assert ws.cell(row=2, column=13).value == "302XC93010"
        assert ws.cell(row=2, column=14).value == "1HN"
        assert ws.cell(row=2, column=15).value == "SERVICE_NOTE"
        # Branch 7 must highlight Col E red
        assert ws.cell(row=2, column=5).fill.start_color.rgb == gen.fill_red.start_color.rgb
        wb.close()

    def test_p0_3_and_p1_6_rev_list_numeric_match_t20_multirev_and_openpyxl_formats(self, tmp_path: Path) -> None:
        assert _MACHINE_COL_RE.match("T20C423NL0")
        assert _MACHINE_EXTRACT_RE.search("BOM_T20C423NL0.xlsm")
        assert _rev_max("99", "100") == "100"

        # Build synthetic BOM with numeric part code stored as int AND multi-rev R3 conflict
        bom_path = tmp_path / "BOM_T20C423NL0.xlsx"
        wb_bom = openpyxl.Workbook()
        ws_r3 = wb_bom.active
        ws_r3.title = "R3"
        ws_r3.append(["Level", "Component number", "Object description", "Quantity", "RevLev"])
        ws_r3.append([1, 36222250, "NUMERIC PART", 2, "02"])
        ws_r3.append([1, "302XC00010", "CONFLICT PART", 1, "02"])
        ws_r3.append([1, "302XC00010", "CONFLICT PART", 1, "01"])
        ws_ct = wb_bom.create_sheet("CTTT")
        ws_ct.append(["SUB", "TRANG", "MÃ LINH KIỆN", "TÊN", "SL", "PHỤ TRÁCH"])
        ws_ct.append(["HONTAI", "01", 36222250, "NUMERIC PART", 2, "Vinh"])
        wb_bom.save(bom_path)
        wb_bom.close()

        # Build Design Rev List with 2 machine columns where same part has different Rev per machine
        rev_path = tmp_path / "RevList_Test.xlsx"
        wb_rev = openpyxl.Workbook()
        ws_rev = wb_rev.active
        ws_rev.title = "本体"
        ws_rev.append(["ユニット", "品番", "品名", "先行組立 Rev", "本生産 Rev", "T20C423NL0", "110C423NL0"])
        ws_rev.append(["FRAME", "36222250", "NUMERIC PART", "02", "02", 2, 0])
        ws_rev.append(["FRAME", "36222250", "NUMERIC PART", "05", "05", 0, 2])
        ws_rev.append(["FRAME", "302XC00010", "CONFLICT PART", "02", "02", 2, 2])
        wb_rev.save(rev_path)
        wb_rev.close()

        report = compare_r3_vs_rev_list(bom_path, rev_path, rev_mode="main", filter_by_machine=True)
        by_code = {r.part_code: r for r in report.rows}
        # Machine A (T20C423NL0) keeps its own Rev "02" instead of being overwritten by Machine B's "05"
        assert by_code["36222250"].target_design_rev == "02"
        assert by_code["36222250"].status == "OK"
        # Multi-rev R3 conflict (02 & 01) must fail as NG_REV_MISMATCH
        assert by_code["302XC00010"].status == "NG_REV_MISMATCH"
        assert by_code["302XC00010"].delta_kind == "r3_multi_rev"

        # Inject via OpenPyXL and verify type-agnostic MATCH + non-'@' formula cols I/J
        inj = inject_rev_list_sheet_into_bom(bom_path, rev_path, rev_mode="main")
        assert inj.error == ""
        wb_chk = openpyxl.load_workbook(bom_path, data_only=False)
        try:
            ws_rl = wb_chk["Rev_List"]
            assert "VALUE(D5)" in str(ws_rl["J5"].value)
            assert "VALUE(D5)" in str(ws_rl["L5"].value)
            assert ws_rl["D5"].number_format == "@"
            assert ws_rl["I5"].number_format != "@"
            assert ws_rl["J5"].number_format != "@"
        finally:
            wb_chk.close()

    def test_p0_5_inheritance_empty_r3_fail_closed_and_openpyxl_plm_pivot_tu(self, tmp_path: Path) -> None:
        bom_path = tmp_path / "BOM_TEST.xlsx"
        wb = openpyxl.Workbook()
        ws_r3 = wb.active
        ws_r3.title = "R3"
        ws_r3.append(["Level", "Component (Material)", "Object Description", "Component Quantity", "Unit", "RevLev"])
        ws_r3.append([1, "PART_KEEP", "KEEP ME", 4, "PC", "01"])
        ws_plm = wb.create_sheet("PLM")
        ws_plm.append(["Level", "Type", "Item Id", "Has Children", "Quantity", "", "", "", "", "Name", "", "Rev", "Status"])
        ws_plm.append([0, "Machine", "110C0V4PH0", "True", 1, "", "", "", "", "ROOT", "", "01", ""])
        ws_plm.append([1, "Part", "PART_OLD", "False", 9, "", "", "", "", "OLD", "", "01", ""])
        wb.save(bom_path)
        wb.close()

        eng = InheritanceEngine()
        # Empty R3 update must fail closed without wiping R3
        res_r3 = eng.update_r3_in_workbook(bom_path, pd.DataFrame())
        assert res_r3.success is False
        wb_r3 = openpyxl.load_workbook(bom_path)
        try:
            assert wb_r3["R3"].cell(row=2, column=2).value == "PART_KEEP"
        finally:
            wb_r3.close()

        # OpenPyXL PLM update must update PLM!T:U and leave Level-0 Row 2 Col N blank
        df_new_plm = pd.DataFrame([
            {"level": 0, "item_id": "110C0V4PH0", "quantity": 1, "item_name": "ROOT", "revision": "01"},
            {"level": 1, "item_id": "PART_NEW", "quantity": 7, "item_name": "NEW", "revision": "02"},
        ])
        res_plm = eng.update_workbook_with_inheritance(bom_path, df_new_plm)
        assert res_plm.success is True
        wb_plm = openpyxl.load_workbook(bom_path, data_only=False)
        try:
            ws_p = wb_plm["PLM"]
            assert ws_p.cell(row=2, column=14).value is None  # Level 0 row Col N blank
            assert ws_p.cell(row=1, column=20).value == "Row Labels"
            tu_map = {ws_p.cell(row=r, column=20).value: ws_p.cell(row=r, column=21).value for r in range(2, 6)}
            assert tu_map.get("PART_NEW") == 7
            assert "PART_OLD" not in tu_map
        finally:
            wb_plm.close()

    def test_p0_6_fail_closed_model_rules_and_normalize_model_name(self, tmp_path: Path) -> None:
        assert normalize_model_name("Virgo2") is None
        assert normalize_model_name("Spica2") is None
        assert normalize_model_name("Libra235ppm") == "Libra2"
        assert normalize_model_name("Sirius2(21ppm)") == "Sirius2"
        assert normalize_model_name("Polaris Next") == "Polaris"

        mgr = BOMFilterManager(base_dir=tmp_path, remote_db_path=tmp_path / "master.db")
        assert len(mgr.get_rules_for_model("Virgo")) > 0
        # Must NOT fall back to Virgo rules for Virgo2
        assert mgr.get_rules_for_model("Virgo2") == []
        counts = mgr.get_model_rule_counts(active_only=True)
        assert counts.get("virgo", 0) == len(mgr.get_rules_for_model("Virgo"))

    def test_p0_7_extract_r3_summary_handles_excel_generator_headers(self) -> None:
        df_r3 = pd.DataFrame([
            {"Level": 1, "Component (Material)": "302XC11110", "Component Quantity": "1,000", "Revision Level (RevLev)": "03"}
        ])
        summary = _extract_r3_summary(df_r3)
        assert len(summary) == 1
        assert summary.iloc[0]["part_code"] == "302XC11110"
        assert summary.iloc[0]["r3_qty"] == 1000.0
        assert summary.iloc[0]["r3_rev"] == "3"

    def test_p1_2_machine_dict_structured_code_fail_closed_and_offline_custom_code(
        self, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        settings_file = tmp_path / "config" / "settings.json"
        monkeypatch.setattr(MachineDictService, "_get_local_settings_path", lambda self: settings_file)
        dict_xlsx = tmp_path / "file_loaimay.xlsx"
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Master"
        ws.append(["Tên máy", "Kiểu", "Thương hiệu", "Mã máy", "Specs"])
        ws.append(["PolarisNext", "MFP", "KDC", "0C0V", ""])
        ws.append(["6thA3KDC", "MFP", "KDC", "02Y4", ""])
        wb.save(dict_xlsx)
        wb.close()

        svc = MachineDictService(excel_path=dict_xlsx)
        svc.load()
        # Registered anchored codes resolve cleanly
        assert svc.get_model_for_machine_code("110C0V4PH0") == "PolarisNext"
        # Unregistered structured codes containing other models' 4-char substrings must stay fail-closed
        assert svc.get_model_for_machine_code("110C990C0V") == ""
        assert svc.get_model_for_machine_code("T10Z9902Y4") == ""

        # Adding an offline custom code (even when Excel is absent) must resolve immediately
        svc_offline = MachineDictService(excel_path=tmp_path / "missing_dict.xlsx")
        assert svc_offline.add_or_update_machine_code("CustomModelX", "C999") is True
        assert svc_offline.get_model_for_machine_code("110C999US0") == "CustomModelX"

    def test_p1_3_and_p1_4_model_pruner_subtree_delete_and_branch_isolation(self) -> None:
        # P1-3: prune_flat_nodes deletes children of pruned node
        nodes = [
            BOMNode(level=0, item_id="ROOT", item_name="ROOT", has_children=True),
            BOMNode(level=2, item_id="ELEC_01", item_name="ELEC UNIT", has_children=True),
            BOMNode(level=3, item_id="PWB_01", item_name="PWB CHILD", has_children=False),
            BOMNode(level=2, item_id="KEEP_01", item_name="FRAME", has_children=False),
        ]
        rule = ModelRule(item_name="ELEC UNIT", match_mode="Full_name", action="prune_node")
        pruned = ModelPruner().prune_flat_nodes(nodes, rules=[rule])
        assert [n.item_id for n in pruned] == ["ROOT", "KEEP_01"]

        # P1-4: branch rule [branch: 3V2XC01080] must NOT match unrelated assembly 3V2XC99999
        branch_rule = ModelRule(
            item_name="SCREW",
            match_mode="Full_name",
            part_code="5MBTPB3008",
            parent_part_code="3V2XC01080",
        )
        child = BOMNode(level=3, item_id="5MBTPB3008", item_name="SCREW")
        unrelated_parent = BOMNode(level=2, item_id="3V2XC99999", item_name="UNRELATED")
        exact_parent = BOMNode(level=2, item_id="3V2XC01080", item_name="EXACT")
        sibling_parent = BOMNode(level=2, item_id="3V2XC01081", item_name="SIBLING")
        assert branch_rule.matches(child, parent=unrelated_parent) is False
        assert branch_rule.matches(child, parent=exact_parent) is True
        assert branch_rule.matches(child, parent=sibling_parent) is True

    def test_p1_5_cttt_total_reference_mode_isolates_missing_source(self, tmp_path: Path) -> None:
        bom_p = tmp_path / "BOM_REFMODE.xlsx"
        wb = openpyxl.Workbook()
        ws_c = wb.active
        ws_c.title = "CTTT"
        ws_c.append(["SUB", "TRANG", "MÃ LINH KIỆN", "TÊN", "SỐ LƯỢNG", "PHỤ TRÁCH"])
        ws_c.append(["U1", "01", "P_COMMON", "COMMON", 2, "Alice"])
        ws_r = wb.create_sheet("R3")
        ws_r.append(["Level", "Component number", "Description", "Quantity"])
        ws_r.append([1, "P_COMMON", "COMMON", 2])
        ws_p = wb.create_sheet("PLM")
        ws_p.append(["Level", "Type", "Item Id", "Has Children", "Quantity", "", "", "", "", "Name"])
        ws_p.append([1, "Part", "P_COMMON", "False", 2, "", "", "", "", "COMMON"])
        ws_p.append([1, "Part", "P_ONLY_PLM", "False", 5, "", "", "", "", "PLM ONLY"])
        wb.save(bom_p)
        wb.close()

        rep_r3 = analyze_bom_cttt_total(bom_p, reference_mode="r3")
        assert "P_ONLY_PLM" not in {r.part_code for r in rep_r3.rows}
        rep_both = analyze_bom_cttt_total(bom_p, reference_mode="both")
        assert "P_ONLY_PLM" in {r.part_code for r in rep_both.rows}

    def test_p1_7_and_member_workbook_parser_merge_and_cs12_no_double_delete(self, tmp_path: Path) -> None:
        m_dir = tmp_path / "110C0V4PH0"
        (m_dir / "phutrach").mkdir(parents=True)
        # Alice archived in phutrach/, Bob active at root -> MUST discover BOTH!
        for path in (m_dir / "phutrach" / "Alice.xlsx", m_dir / "Bob.xlsx"):
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "CTTT"
            ws.append(["title"])
            ws.append(["Unit", "Page", "MÃ LK", "Name", "Qty", "PIC", "PLM Qty"])
            ws.append(["U1", "01", "MÃ LK", "Header Row", 1, "PIC", 99])
            ws.append(["U1", "01", "P_HALF", "HALF PART", "0,5", "PIC", 99])
            ws.append(["U1", "01", "P_BLANK", "BLANK QTY", None, "PIC", 99])
            wb.save(path)
            wb.close()

        discovered = discover_member_workbooks(m_dir)
        assert {p.stem for p in discovered} == {"Alice", "Bob"}

        parsed = parse_cttt_rows_from_grid(
            [
                ("U1", "01", "MÃ LK", "Header Row", 1, "PIC", 99),
                ("U1", "01", "P_HALF", "HALF PART", "0,5", "PIC", 99),
                ("U1", "01", "P_BLANK", "BLANK QTY", None, "PIC", 99),
            ],
            machine_code="110C0V4PH0",
            engineer_name="Bob",
        )
        assert len(parsed) == 2
        assert parsed[0]["SỐ LƯỢNG"] == 0.5
        assert parsed[1]["SỐ LƯỢNG"] == 0

        # Already-aligned CS12 .xlsx (Object description at col 8 / index 7) must NOT have col H deleted twice
        r3_xlsx = tmp_path / "R3_aligned.xlsx"
        wb_r3 = openpyxl.Workbook()
        ws = wb_r3.active
        ws.append(["Dynamic List Display"])
        for _ in range(8):
            ws.append([None])
        # Row 10: already aligned (index 7 = Object description, index 9 = Quantity)
        ws.append([None, "Item", "Lev", None, "Component number", None, "RevLev", "Object description", "Un", "Quantity"])
        ws.append([None])
        ws.append([None, "0010", "1", None, "302XC11110", None, "01", "GEAR MAIN", "PC", "1,000"])
        wb_r3.save(r3_xlsx)
        wb_r3.close()

        aligned_rows = parse_raw_r3_to_cs12_17cols(r3_xlsx)
        assert aligned_rows[11][7] == "GEAR MAIN"
        assert aligned_rows[11][9] == 1000

    def test_p1_8_msi_main_drive_not_hontai_and_short_plm_not_wildcard(self) -> None:
        master = FixSerialMaster()
        master.add_subunit("3V2XC01080", "1HN", "")
        engine = MSIEngine(master=master)
        # Short PLM token "3V" must NOT falsely match unit "3V2XC01080"
        r_short = engine.evaluate_row("3V2XC01080", "1HN", "-", plm_part_codes=["3V"])
        assert r_short.in_plm is False

        # "MAIN DRIVE ASSY" on last row must NOT be treated as Hontai
        df_m = pd.DataFrame([
            {"MÃ UNIT": "3V2XC01080", "TÊN UNIT": "MAIN DRIVE ASSY", "3 KÝ TỰ MSI": "1HN", "SERVICE": "-"}
        ])
        out = engine.evaluate_table(df_m, plm_part_codes=["3V2XC01080"])
        assert out.iloc[0]["KẾT QUẢ"] == "OK"

    def test_p1_9_resilient_r3_parser_captures_lev_column(self, tmp_path: Path) -> None:
        tsv = tmp_path / "R3_sample.xls"
        tsv.write_text(
            "Dynamic List Display\n"
            "\n"
            "Item\tLev\tComponent number\tObject description\tQuantity\tRevLev\n"
            "0010\t2\t302XC12340\tGEAR\t4\t01\n",
            encoding="utf-8",
        )
        df = ResilientR3Parser().parse(tsv)
        assert "level" in df.columns
        assert str(df.iloc[0]["level"]).strip() == "2"

    def test_p1_10_filter_discrepancies_skips_blank_pivot_row(self, tmp_path: Path) -> None:
        bom_p = tmp_path / "BOM_BLANK.xlsx"
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "CTTT_Total"
        ws.append(["Row Labels", "Sum", "", "Check", "Diff R3", "KQ SS R3", "Diff PLM", "KQ SS PLM", "Name", "PIC", "Note"])
        ws.append(["(blank)", 0, "", "NG", 0, "NG", 0, "NG", "", "", ""])
        ws.append(["PART_OK", 2, "", "OK", 0, "OK", 0, "OK", "OK", "Vinh", ""])
        ws.append(["PART_NG", 3, "", "NG", 1, "NG", 1, "NG", "NG", "Vinh", ""])
        wb.save(bom_p)
        wb.close()

        counts = filter_discrepancies_in_workbook(bom_p)
        assert counts["CTTT_Total"] == 1


class TestConcurrencyLeaksAndRefactor:
    """Verify QThread detachment, SQLite thread safety, bounded caches, and modular re-exports."""

    def test_detach_running_qthread_prevents_destroy_abort(self, qapp) -> None:
        gate = threading.Event()

        class _SlowWorker(QThread):
            def run(self) -> None:
                gate.wait(timeout=2.0)

        wk = _SlowWorker()
        wk.start()
        try:
            detach_running_qthread(wk, wait_ms=20)
            assert wk in _DETACHED_QTHREADS
        finally:
            gate.set()
            wk.wait(2000)
            for _ in range(10):
                QCoreApplication.processEvents()
                if wk not in _DETACHED_QTHREADS:
                    break
                time.sleep(0.02)
        assert wk not in _DETACHED_QTHREADS

    def test_dual_write_sqlite_concurrent_reads_and_backups_are_thread_safe(self, tmp_path: Path) -> None:
        remote_db = tmp_path / "remote" / "ssbom_master.db"
        member_mgr = MemberDatabaseManager(base_dir=tmp_path, remote_db_path=remote_db)
        filter_mgr = BOMFilterManager(base_dir=tmp_path, remote_db_path=remote_db)

        errors: list[Exception] = []

        def _worker(i: int) -> None:
            try:
                if i % 2 == 0:
                    member_mgr._ensure_cache_fresh(force=True)
                    assert len(member_mgr.get_members()) > 0
                else:
                    filter_mgr._ensure_cache_fresh(force=True)
                    assert len(filter_mgr.get_model_rule_counts()) > 0
            except Exception as exc:
                errors.append(exc)

        with ThreadPoolExecutor(max_workers=6) as pool:
            list(pool.map(_worker, range(18)))
        assert errors == []

    def test_report_cache_lru_cap_and_theme_icon_cache(self, qapp) -> None:
        _REPORT_CACHE.clear()
        for i in range(_REPORT_CACHE_MAX_SIZE + 5):
            _report_cache_put((f"file_{i}.xlsm", float(i), i, "both"), object())  # type: ignore[arg-type]
        assert len(_REPORT_CACHE) == _REPORT_CACHE_MAX_SIZE
        assert ("file_0.xlsm", 0.0, 0, "both") not in _REPORT_CACHE
        _REPORT_CACHE.clear()

        tm = get_theme_manager()
        ic1 = tm.get_styled_icon("clipboard", size=QSize(14, 14))
        ic2 = tm.get_styled_icon("clipboard", size=14)  # type: ignore[arg-type]
        assert not ic1.isNull()
        assert not ic2.isNull()
        assert len(tm._icon_cache) >= 1

    def test_tier1_modular_reexports_backward_compatibility(self) -> None:
        from src.core.leader_models import LeaderSessionState as CoreSessionState
        from src.gui.leader_email_dialog import EmailPreviewDialog as ModEmailDlg
        from src.gui.leader_view import (
            BatchReconciliationWorker,
            BomKanbanCardWidget,
            EmailPreviewDialog,
            KPICardWidget,
            LeaderSessionState,
            MachineBatchPickerDialog,
            NoScrollComboBox,
            RichEmailEditorWidget,
            WizardStepHeader,
            sanitize_machine_code,
        )
        from src.gui.leader_widgets import KPICardWidget as ModKpiCard

        assert LeaderSessionState is CoreSessionState
        assert EmailPreviewDialog is ModEmailDlg
        assert KPICardWidget is ModKpiCard
        assert FormSsbomBatchSession is ExcelComSession
        assert rgb_to_excel_bgr("#0F4B7A") == 0x7A4B0F
        assert coerce_excel_general_value("36222250") == 36222250
        assert sanitize_machine_code("CON") == "M_CON"
        assert all(
            obj is not None
            for obj in (
                BatchReconciliationWorker,
                BomKanbanCardWidget,
                MachineBatchPickerDialog,
                NoScrollComboBox,
                RichEmailEditorWidget,
                WizardStepHeader,
            )
        )


class TestWave2AuditRegressionFixes:
    """Regression locks for every P0/P1/P2 finding from the independent Wave-2 audit."""

    def test_p0_1_detach_shadowed_finished_signal_on_success_and_error(
        self, qapp, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        from src.gui.pcd_plan_dialog import PCDSharePointDownloadWorker

        gate_ok = threading.Event()
        fake_plan = tmp_path / "plan.xlsx"
        fake_plan.write_bytes(b"ok")

        def _slow_ok(year: int, month: int, progress_callback=None) -> Path:
            gate_ok.wait(timeout=2.0)
            return fake_plan

        monkeypatch.setattr(
            "src.services.pcd_sharepoint_automation.download_pcd_plan_from_sharepoint", _slow_ok
        )
        w_ok = PCDSharePointDownloadWorker(year=2026, month=12)
        w_ok.start()
        try:
            detach_running_qthread(
                w_ok, wait_ms=20, signals=(w_ok.progress, w_ok.finished, w_ok.error)
            )
            assert w_ok in _DETACHED_QTHREADS
        finally:
            gate_ok.set()
            w_ok.wait(2000)
            for _ in range(15):
                QCoreApplication.processEvents()
                if w_ok not in _DETACHED_QTHREADS:
                    break
                time.sleep(0.02)
        assert w_ok not in _DETACHED_QTHREADS

        # Also test error exit path (shadowed finished(Path) is NOT emitted, only C++ QThread::finished())
        gate_err = threading.Event()

        def _slow_err(year: int, month: int, progress_callback=None) -> Path:
            gate_err.wait(timeout=2.0)
            raise RuntimeError("simulated network error")

        monkeypatch.setattr(
            "src.services.pcd_sharepoint_automation.download_pcd_plan_from_sharepoint", _slow_err
        )
        w_err = PCDSharePointDownloadWorker(year=2026, month=12)
        w_err.start()
        try:
            detach_running_qthread(
                w_err, wait_ms=20, signals=(w_err.progress, w_err.finished, w_err.error)
            )
            assert w_err in _DETACHED_QTHREADS
        finally:
            gate_err.set()
            w_err.wait(2000)
            for _ in range(15):
                QCoreApplication.processEvents()
                if w_err not in _DETACHED_QTHREADS:
                    break
                time.sleep(0.02)
        assert w_err not in _DETACHED_QTHREADS

    def test_p0_2_bom_update_worker_and_step4_respect_r3_fail_closed(
        self, qapp, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        from PyQt6.QtWidgets import QMessageBox
        from src.core.inheritance_engine import InheritanceEngine, InheritanceSummary
        from src.gui.bom_update_dialog import BOMUpdateWorker
        from src.gui.leader_view import LeaderWorkspaceView

        bom_p = tmp_path / "BOM_TEST.xlsx"
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "R3"
        ws.append(["Header", "Component", "Desc", "Qty"])
        ws.append([1, "P1", "Part 1", 2])
        wb.save(bom_p)
        wb.close()

        empty_r3 = tmp_path / "R3_empty.xlsx"
        wb2 = openpyxl.Workbook()
        ws2 = wb2.active
        ws2.append(["Component", "Qty"])
        wb2.save(empty_r3)
        wb2.close()

        # 1. BOMUpdateWorker must emit finished_signal(False, ...) when R3 summary.success is False
        worker = BOMUpdateWorker(
            bom_file=bom_p,
            plm_file=None,
            r3_file=empty_r3,
            do_plm=False,
            do_r3=True,
            archive_raw_files=False,
        )
        outcomes: list[tuple[bool, str]] = []
        worker.finished_signal.connect(lambda ok, msg, _res: outcomes.append((ok, msg)))
        worker.run()
        assert len(outcomes) == 1
        assert outcomes[0][0] is False

        # 2. Step4._on_update_r3_clicked must warn (not show success popup) when summary.success is False
        view = LeaderWorkspaceView(base_dir=tmp_path)
        try:
            step4 = view.step4_widget
            monkeypatch.setattr(
                step4,
                "_get_active_machine_context",
                lambda: ("M1", None, "VIRGO2", tmp_path, bom_p),
            )
            monkeypatch.setattr(step4, "_find_or_browse_file", lambda *a, **k: empty_r3)
            monkeypatch.setattr(
                InheritanceEngine,
                "update_r3_in_workbook",
                lambda self, **kw: InheritanceSummary(
                    total_new_parts=0,
                    inherited_count=0,
                    new_unannotated_count=0,
                    archived_sheet_name="",
                    success=False,
                    message="Empty R3 file rejected",
                ),
            )
            warn_calls: list[str] = []
            info_calls: list[str] = []
            crit_calls: list[str] = []
            monkeypatch.setattr(QMessageBox, "warning", lambda *a, **k: warn_calls.append(str(a)))
            monkeypatch.setattr(QMessageBox, "information", lambda *a, **k: info_calls.append(str(a)))
            monkeypatch.setattr(QMessageBox, "critical", lambda *a, **k: crit_calls.append(str(a)))

            step4._on_update_r3_clicked()
            assert crit_calls == [], f"Unexpected QMessageBox.critical: {crit_calls}"
            assert len(warn_calls) == 1
            assert len(info_calls) == 0
        finally:
            view.close()

    def test_p1_1_embedded_thousands_and_filter_discrepancies_qty(self, tmp_path: Path) -> None:
        assert parse_quantity("1,000.50 PC", extract_embedded=True) == 1000.5
        assert parse_quantity("1.250,50 EA", extract_embedded=True) == 1250.5
        assert parse_quantity("QTY: -1,250.50 PC", extract_embedded=True) == -1250.5
        assert parse_quantity("1,000 PC", extract_embedded=True) == 1000.0

        # filter_discrepancies_in_workbook must parse "1,000" as 1000.0 (NOT 1.0!)
        bom_p = tmp_path / "BOM_THOUSAND.xlsx"
        wb = openpyxl.Workbook()
        ws_tot = wb.active
        ws_tot.title = "CTTT_Total"
        ws_tot.append(["Row Labels", "Sum", "", "Check", "Diff R3", "KQ SS R3", "Diff PLM", "KQ SS PLM", "Name", "PIC", "Note"])
        ws_tot.append(["PART_1000", "1,000", "", "", "", "", "", "", "Big Qty", "Vinh", ""])
        ws_r3 = wb.create_sheet("R3")
        ws_r3.append(["Item", "Component number", "Desc", "Quantity"])
        ws_r3.append(["0010", "PART_1000", "Big Qty", 1000])
        wb.save(bom_p)
        wb.close()

        counts = filter_discrepancies_in_workbook(bom_p)
        assert counts["CTTT_Total"] == 0

    def test_p1_2_inheritance_float64_part_code_matching(self) -> None:
        engine = InheritanceEngine()
        df_new = pd.DataFrame({"part_code": [36222250.0, "302XC99990"]})
        df_old = pd.DataFrame(
            {
                "part_code": ["36222250", "302XC99990"],
                "giai_thich": ["Float64 inherited OK", "Text inherited OK"],
                "phu_trach": ["Vinh", "An"],
                "quan_ly_check": ["OK", "OK"],
            }
        )
        res = engine.match_index_mix(df_new, df_old)
        assert list(res["giai_thich"]) == ["Float64 inherited OK", "Text inherited OK"]

    def test_p1_3_rev_list_conflict_scoped_per_machine(self, tmp_path: Path) -> None:
        rev_xlsx = tmp_path / "rev_conflict_scope.xlsx"
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "FUSER"
        ws.append(["品番", "品名", "先行組立 Rev", "本生産 Rev", "110C0V4PH0", "110C0V4JP0"])
        # Machine A (110C0V4PH0) only uses clean Rev 01; Machine B (110C0V4JP0) has conflicting rows 01 and 02
        ws.append(["302XC11110", "GEAR A", "01", "01", 1, 1])
        ws.append(["302XC11110", "GEAR A", "02", "02", 0, 1])
        wb.save(rev_xlsx)
        wb.close()

        bom_a = tmp_path / "BOM_110C0V4PH0.xlsx"
        wb_a = openpyxl.Workbook()
        ws_a = wb_a.active
        ws_a.title = "R3"
        ws_a.append(["Component number", "Object description", "RevLev", "Quantity"])
        ws_a.append(["302XC11110", "GEAR A", "01", 1])
        wb_a.save(bom_a)
        wb_a.close()

        bom_b = tmp_path / "BOM_110C0V4JP0.xlsx"
        wb_b = openpyxl.Workbook()
        ws_b = wb_b.active
        ws_b.title = "R3"
        ws_b.append(["Component number", "Object description", "RevLev", "Quantity"])
        ws_b.append(["302XC11110", "GEAR A", "02", 1])
        wb_b.save(bom_b)
        wb_b.close()

        rep_a = compare_r3_vs_rev_list(bom_a, rev_xlsx, rev_mode="main")
        row_a = next(r for r in rep_a.rows if r.part_code == "302XC11110")
        assert row_a.status == "OK"
        assert row_a.has_rev_conflict is False
        assert row_a.delta_kind == ""
        assert "[Rev conflict" not in row_a.notes

        rep_b = compare_r3_vs_rev_list(bom_b, rev_xlsx, rev_mode="main")
        row_b = next(r for r in rep_b.rows if r.part_code == "302XC11110")
        assert row_b.has_rev_conflict is True
        assert "[Rev conflict: 01 / 02]" in row_b.notes

    def test_p1_4_cttt_quick_view_save_respects_lru_cap(
        self, qapp, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        from PyQt6.QtWidgets import QMessageBox
        from src.core.cttt_total_analyzer import (
            CtttColKWriteResult,
            CtttTotalAnalysisReport,
            CtttTotalPartRow,
        )
        from src.gui.cttt_total_quick_view_dialog import CtttTotalQuickViewDialog

        monkeypatch.setattr(QMessageBox, "information", lambda *a, **k: QMessageBox.StandardButton.Ok)
        monkeypatch.setattr(QMessageBox, "warning", lambda *a, **k: QMessageBox.StandardButton.Ok)

        _REPORT_CACHE.clear()
        for i in range(_REPORT_CACHE_MAX_SIZE):
            _report_cache_put((f"old_{i}.xlsm", float(i), i, "both"), object())  # type: ignore[arg-type]

        bom_p = tmp_path / "BOM_CACHE.xlsm"
        bom_p.write_bytes(b"stub")
        st = bom_p.stat()

        dlg = CtttTotalQuickViewDialog(bom_path=None)
        try:
            dlg.bom_path = bom_p
            dlg.report = CtttTotalAnalysisReport(
                bom_path=bom_p,
                mtime=st.st_mtime,
                file_size=st.st_size,
                reference_mode="both",
                has_plm=True,
                has_r3=True,
                rows=[
                    CtttTotalPartRow(
                        part_code="P1",
                        part_name="Part 1",
                        cttt_qty=1.0,
                        r3_qty=2.0,
                        plm_qty=2.0,
                        kq_r3="NG",
                        kq_plm="NG",
                        overall_check="NG",
                        diff_r3=-1.0,
                        diff_plm=-1.0,
                        discrepancy_type="UNDER",
                        explanation_col_k="",
                    )
                ],
                member_summaries=[],
                unit_ownership_r3={},
                unit_ownership_plm={},
                kpi={"unexplained_ng_count": 1},
            )
            dlg._handle_save_col_k_done(
                CtttColKWriteResult(
                    bom_path=bom_p,
                    updated_codes=["P1"],
                    updated_count=1,
                    used_excel_com=False,
                ),
                {"P1": "Explained"},
            )
            assert len(_REPORT_CACHE) <= _REPORT_CACHE_MAX_SIZE
        finally:
            dlg.close()
            _REPORT_CACHE.clear()

    def test_p1_5_dual_write_id_parity_and_local_migration(
        self, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        import sqlite3

        # 1. AUTOINCREMENT ID parity when local cache had diverged sequence
        remote_dir = tmp_path / "remote"
        remote_dir.mkdir(parents=True, exist_ok=True)
        remote_db = remote_dir / "ssbom_master.db"
        mgr = BOMFilterManager(base_dir=tmp_path, remote_db_path=remote_db)
        # Artificially bump sqlite_sequence ONLY in local cache to simulate prior drift
        with sqlite3.connect(str(mgr.local_cache_path)) as conn:
            conn.execute("UPDATE sqlite_sequence SET seq = seq + 50 WHERE name = 'bolocbom_rules';")
            conn.commit()

        new_id = mgr.add_rule("TEST_PARITY_MODEL", "302XC99999", "contains", "parity test")
        assert new_id > 0
        assert mgr.last_write_used_fallback is False
        with sqlite3.connect(str(remote_db)) as r_conn, sqlite3.connect(str(mgr.local_cache_path)) as l_conn:
            r_row = r_conn.execute("SELECT id FROM bolocbom_rules WHERE model_name='TEST_PARITY_MODEL'").fetchone()
            l_row = l_conn.execute("SELECT id FROM bolocbom_rules WHERE model_name='TEST_PARITY_MODEL'").fetchone()
            assert r_row is not None and l_row is not None
            assert r_row[0] == l_row[0] == new_id

        # 2. Warm UNC fast startup still migrates missing `machine_names` column on local cache
        legacy_dir = tmp_path / "legacy_member"
        legacy_cache = legacy_dir / "local_cache.db"
        legacy_dir.mkdir(parents=True, exist_ok=True)
        with sqlite3.connect(str(legacy_cache)) as conn:
            conn.execute(
                """
                CREATE TABLE members (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    account_id TEXT UNIQUE NOT NULL,
                    full_name TEXT NOT NULL,
                    department TEXT NOT NULL,
                    default_sub_unit TEXT DEFAULT '',
                    is_active INTEGER DEFAULT 1,
                    notes TEXT DEFAULT ''
                );
                """
            )
            conn.execute(
                "INSERT INTO members (account_id, full_name, department) VALUES ('Legacy1', 'Legacy User', 'Cơ 1');"
            )
            conn.commit()

        monkeypatch.setattr(MemberDatabaseManager, "_schedule_async_cache_refresh", lambda self: None)
        mem_mgr = MemberDatabaseManager.__new__(MemberDatabaseManager)
        mem_mgr.base_dir = legacy_dir
        mem_mgr.remote_db_path = Path(r"\\fake-unc-server\share\ssbom_master.db")
        mem_mgr.local_cache_path = legacy_cache
        mem_mgr.excel_path = legacy_dir / "Danhsachthanhvien.xlsx"
        mem_mgr._last_cache_sync_time = 0.0
        mem_mgr._remote_check_cache = (0.0, False)
        mem_mgr.initialize_database()

        with sqlite3.connect(str(legacy_cache)) as conn:
            cols = [r[1] for r in conn.execute("PRAGMA table_info(members);").fetchall()]
            assert "machine_names" in cols

    def test_p1_6_form_ssbom_openpyxl_translates_all_formula_columns(self) -> None:
        from src.reporting.form_ssbom_builder import FormSsbomTemplateBuilder

        wb = openpyxl.Workbook()
        ws_c = wb.active
        ws_c.title = "CTTT"
        seed_cttt = {
            7: "=VLOOKUP(C3,PLM!T:U,2,0)",
            8: '=IF(G3=E3,"OK","NG")',
            9: "=VLOOKUP(C3,PLM!C:L,10,0)",
            11: "=VLOOKUP(C3,'R3'!W:X,2,0)",
            12: '=IF(K3=E3,"OK","NG")',
            13: "=VLOOKUP(C3,'R3'!E:G,3,0)",
            14: '=IF(M3=I3,"OK","NG")',
            18: '=IF(OR(G3=0,K3=0,N3="NG"),"NG","OK")',
            24: '=IF(C3="","",C3)',
            25: '=IF(E3="","",E3)',
        }
        for col_i, formula in seed_cttt.items():
            ws_c.cell(row=3, column=col_i, value=formula)

        FormSsbomTemplateBuilder._extend_sheet_formulas_openpyxl(
            ws_c,
            col_indices=list(range(7, 17)) + list(range(18, 26)),
            seed_row=3,
            target_last_row=8,
        )
        assert ws_c["G8"].value == "=VLOOKUP(C8,PLM!T:U,2,0)"
        assert ws_c["H8"].value == '=IF(G8=E8,"OK","NG")'
        assert ws_c["L8"].value == '=IF(K8=E8,"OK","NG")'
        assert ws_c["R8"].value == '=IF(OR(G8=0,K8=0,N8="NG"),"NG","OK")'
        assert ws_c["X8"].value == '=IF(C8="","",C8)'
        assert ws_c["Y8"].value == '=IF(E8="","",E8)'

        ws_t = wb.create_sheet("CTTT_Total")
        seed_tot = {
            3: "=B3",
            4: '=IF(A3="","",IF(IFERROR(AND(F3="OK",H3="OK"),FALSE),"OK","NG"))',
            5: "=VLOOKUP(A3,'R3'!W:X,2,0)",
            6: '=IF(C3=E3,"OK","NG")',
            7: '=IF(OR(A3="",COUNTIF(PLM!C:C,A3)=0),NA(),SUMIF(PLM!C:C,A3,PLM!E:E))',
            8: '=IF(C3=G3,"OK","NG")',
            9: "=VLOOKUP(A3,CTTT!C:D,2,0)",
            10: "=VLOOKUP(A3,CTTT!C:F,4,0)",
        }
        for col_i, formula in seed_tot.items():
            ws_t.cell(row=3, column=col_i, value=formula)

        FormSsbomTemplateBuilder._extend_sheet_formulas_openpyxl(
            ws_t,
            col_indices=list(range(3, 11)),
            seed_row=3,
            target_last_row=7,
        )
        assert ws_t["C7"].value == "=B7"
        assert ws_t["D7"].value == '=IF(A7="","",IF(IFERROR(AND(F7="OK",H7="OK"),FALSE),"OK","NG"))'
        assert ws_t["G7"].value == '=IF(OR(A7="",COUNTIF(PLM!C:C,A7)=0),NA(),SUMIF(PLM!C:C,A7,PLM!E:E))'
        assert ws_t["J7"].value == "=VLOOKUP(A7,CTTT!C:F,4,0)"
        wb.close()

    def test_p2_concurrent_theme_save_atomic(self, tmp_path: Path) -> None:
        import json
        from src.gui.styles.theme_manager import ThemeManager

        cfg = tmp_path / "settings.json"
        cfg.write_text(json.dumps({"other_key": "keep_me", "theme": "light"}), encoding="utf-8")
        tm = ThemeManager(config_path=cfg)

        errors: list[Exception] = []

        def _writer(i: int) -> None:
            try:
                tm.save_theme("dark" if i % 2 else "light")
            except Exception as exc:
                errors.append(exc)

        with ThreadPoolExecutor(max_workers=8) as pool:
            list(pool.map(_writer, range(32)))

        assert errors == []
        final = json.loads(cfg.read_text(encoding="utf-8"))
        assert final["other_key"] == "keep_me"
        assert final["theme"] in ("light", "dark")
