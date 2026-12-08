"""Unit and GUI tests for Feature 1: Quick-View CTTT_Total Discrepancy & Member Attribution."""

from __future__ import annotations

from pathlib import Path
import shutil
from unittest.mock import patch

import openpyxl
import pytest
from PyQt6.QtCore import Qt
from PyQt6.QtWidgets import QApplication, QMessageBox

from src.core.cttt_total_analyzer import (
    CtttTotalAnalysisReport,
    analyze_bom_cttt_total,
    export_cttt_total_analysis_to_excel,
    save_cttt_total_explanations_to_bom,
)
from src.gui.cttt_total_quick_view_dialog import CtttTotalQuickViewDialog
from src.gui.styles import get_theme_manager
from src.ui.i18n import get_i18n


@pytest.fixture
def qapp() -> QApplication:
    app = QApplication.instance()
    if app is None:
        app = QApplication([])
    return app


def _wait_for_report(app: QApplication, dlg: CtttTotalQuickViewDialog, timeout_ms: int = 8000) -> CtttTotalAnalysisReport:
    """Pump Qt events until background worker completes loading report."""
    import time

    deadline = time.monotonic() + (timeout_ms / 1000.0)
    while dlg.report is None and time.monotonic() < deadline:
        app.processEvents()
        time.sleep(0.02)
    app.processEvents()
    assert dlg.report is not None, "Timed out waiting for CtttTotalQuickViewDialog report load"
    return dlg.report


def _build_synthetic_bom_workbook(path: Path) -> Path:
    """Create a realistic workbook with CTTT, R3, PLM, PLM_old1, and formula-uncached CTTT_Total."""
    wb = openpyxl.Workbook()

    # Sheet 1: CTTT
    ws_cttt = wb.active
    ws_cttt.title = "CTTT"
    ws_cttt.append(["", "", "", "", "", "", "", ""])
    ws_cttt.append(["Sub", "Trang", "Mã linh kiện", "Tên linh kiện", "Số lượng", "Phụ trách", "Ghi chú"])
    cttt_rows = [
        # Single-owner OK part (U1 -> Alice)
        ["U1", "1", "P_OK", "OK BRACKET", 2, "Alice", ""],
        # Single-owner over-entry (U1 -> Alice: entered 5 vs R3=3, PLM=3)
        ["U1", "2", "P_OVER_SINGLE", "OVER SCREW", 5, "Alice", ""],
        # Multi-member over-entry via Unit attribution:
        # Alice owns U1 (pure), Bob owns U2 (pure) -> part in U1 has R3=2, part in U2 has R3=2 (total R3=4).
        # Alice entered 4 (over by +2), Bob entered 2 (exact).
        ["U1", "3", "P_MULTI_OVER", "MULTI WASHER", 4, "Alice", ""],
        ["U2", "1", "P_MULTI_OVER", "MULTI WASHER", 2, "Bob", ""],
        # Unit purity training rows for Alice (U1) and Bob (U2)
        ["U1", "4", "P_A1", "ALICE PART 1", 1, "Alice", ""],
        ["U1", "5", "P_A2", "ALICE PART 2", 1, "Alice", ""],
        ["U1", "6", "P_A3", "ALICE PART 3", 1, "Alice", ""],
        ["U2", "2", "P_B1", "BOB PART 1", 1, "Bob", ""],
        ["U2", "3", "P_B2", "BOB PART 2", 1, "Bob", ""],
        ["U2", "4", "P_B3", "BOB PART 3", 1, "Bob", ""],
        # Ref mismatch (CTTT == R3 = 4, but PLM = 2) -> REF_MISMATCH under Bob
        ["U2", "5", "P_REF_MISMATCH", "SENSOR ASSY", 4, "Bob", ""],
        # Low-purity shared unit U_SHARED (Charlie 1 part, Dave 1 part -> purity 0.5 < 0.7 -> suspected)
        ["U_SHARED", "1", "P_SH1", "SHARED COVER 1", 1, "Charlie", ""],
        ["U_SHARED", "2", "P_SH2", "SHARED COVER 2", 1, "Dave", ""],
        # Under-entry in shared unit entered by Charlie alone -> still exact single CTTT owner
        ["U_SHARED", "3", "P_UNDER_SOLO", "SOLO GEAR", 1, "Charlie", "Thieu do tach kum"],
        # Missing on PLM only (in CTTT=2, R3=2, missing PLM)
        ["U1", "7", "P_NO_PLM", "R3 ONLY BOLT", 2, "Alice", ""],
    ]
    for r in cttt_rows:
        ws_cttt.append(r)

    # Sheet 2: R3
    ws_r3 = wb.create_sheet("R3")
    ws_r3.append(["Level", "Part Number", "Description", "Qty"])
    r3_rows = [
        [0, "MACH01", "MACHINE ROOT", 1],
        [2, "UNIT_U1", "UNIT ONE (U1)", 1],
        [3, "P_OK", "OK BRACKET", 2],
        [3, "P_OVER_SINGLE", "OVER SCREW", 3],
        [3, "P_MULTI_OVER", "MULTI WASHER", 2],
        [3, "P_A1", "ALICE PART 1", 1],
        [3, "P_A2", "ALICE PART 2", 1],
        [3, "P_A3", "ALICE PART 3", 1],
        [3, "P_NO_PLM", "R3 ONLY BOLT", 2],
        [3, "P_MISSING_ZERO", "FORGOTTEN CLIP", 3],  # in U1 -> Alice forgot!
        [2, "UNIT_U2", "UNIT TWO (U2)", 1],
        [3, "P_MULTI_OVER", "MULTI WASHER", 2],
        [3, "P_B1", "BOB PART 1", 1],
        [3, "P_B2", "BOB PART 2", 1],
        [3, "P_B3", "BOB PART 3", 1],
        [3, "P_REF_MISMATCH", "SENSOR ASSY", 4],
        [2, "UNIT_SHARED", "SHARED UNIT", 1],
        [3, "P_SH1", "SHARED COVER 1", 1],
        [3, "P_SH2", "SHARED COVER 2", 1],
        [3, "P_UNDER_SOLO", "SOLO GEAR", 3],
        [3, "P_LOW_PURITY_ZERO", "SHARED FORGOTTEN PIN", 2],
    ]
    for r in r3_rows:
        ws_r3.append(r)

    # Sheet 3: PLM
    ws_plm = wb.create_sheet("PLM")
    ws_plm.append(["Level", "Item Type", "Item ID", "Quantity", "Item Name"])
    plm_rows = [
        [0, "Assembly", "MACH01", 1, "MACHINE ROOT"],
        [2, "Assembly", "UNIT_U1", 1, "UNIT ONE (U1)"],
        [3, "Part", "P_OK", 2, "OK BRACKET"],
        [3, "Part", "P_OVER_SINGLE", 3, "OVER SCREW"],
        [3, "Part", "P_MULTI_OVER", 2, "MULTI WASHER"],
        [3, "Part", "P_A1", 1, "ALICE PART 1"],
        [3, "Part", "P_A2", 1, "ALICE PART 2"],
        [3, "Part", "P_A3", 1, "ALICE PART 3"],
        [3, "Part", "P_MISSING_ZERO", 3, "FORGOTTEN CLIP"],
        [2, "Assembly", "UNIT_U2", 1, "UNIT TWO (U2)"],
        [3, "Part", "P_MULTI_OVER", 2, "MULTI WASHER"],
        [3, "Part", "P_B1", 1, "BOB PART 1"],
        [3, "Part", "P_B2", 1, "BOB PART 2"],
        [3, "Part", "P_B3", 1, "BOB PART 3"],
        [3, "Part", "P_REF_MISMATCH", 2, "SENSOR ASSY"],
        [2, "Assembly", "UNIT_SHARED", 1, "SHARED UNIT"],
        [3, "Part", "P_SH1", 1, "SHARED COVER 1"],
        [3, "Part", "P_SH2", 1, "SHARED COVER 2"],
        [3, "Part", "P_UNDER_SOLO", 3, "SOLO GEAR"],
        [3, "Part", "P_LOW_PURITY_ZERO", 2, "SHARED FORGOTTEN PIN"],
    ]
    for r in plm_rows:
        ws_plm.append(r)

    # Sheet 4: PLM_old1 (must be completely ignored by analyzer)
    ws_old = wb.create_sheet("PLM_old1")
    ws_old.append(["Level", "Item Type", "Item ID", "Quantity", "Item Name"])
    ws_old.append([3, "Part", "P_OK", 999, "OLD IGNORED DATA"])

    # Sheet 5: CTTT_Total with Col K explanation notes (and uncached formulas in check cols)
    ws_tot = wb.create_sheet("CTTT_Total")
    ws_tot.append([
        "Row Labels", "Sum of Số lượng", "", "Check",
        "So Sánh SL R3", "KQ SS R3", "So sánh SL PLM", "KQ SS PLM",
        "Tên linh kiện", "Phụ trách", "Giải thích sai khác SL CTTT/R3/PLM",
    ])
    ws_tot.append(["P_OVER_SINGLE", "=SUMIF(...)", "", "NG", "=E2", "NG", "=G2", "NG", "OVER SCREW", "Alice", "Chot dung R3 3 cai"])
    ws_tot.append(["P_MULTI_OVER", "=SUMIF(...)", "", "NG", "=E3", "NG", "=G3", "NG", "MULTI WASHER", "Alice", ""])

    wb.save(path)
    wb.close()
    return path


class TestCtttTotalAnalyzer:
    """Core logic tests for live CTTT_Total analysis and member attribution."""

    def test_analyze_cttt_total_parity_and_attribution(self, tmp_path: Path):
        bom_path = _build_synthetic_bom_workbook(tmp_path / "BOM_TEST.xlsx")
        report = analyze_bom_cttt_total(bom_path)

        assert report.has_r3 is True
        assert report.has_plm is True

        by_code = {r.part_code: r for r in report.rows}

        # PLM_old1 must NOT pollute P_OK quantity
        r_ok = by_code["P_OK"]
        assert r_ok.overall_check == "OK"
        assert r_ok.cttt_qty == 2
        assert r_ok.plm_qty == 2
        assert r_ok.r3_qty == 2

        # Single-owner over-entry + Col K note preserved
        r_over = by_code["P_OVER_SINGLE"]
        assert r_over.discrepancy_type == "OVER"
        assert r_over.overall_check == "NG"
        assert r_over.diff_r3 == 2
        assert r_over.explanation_col_k == "Chot dung R3 3 cai"
        assert len(r_over.attributions) == 1
        assert r_over.attributions[0].member == "Alice"
        assert r_over.attributions[0].delta == 2
        assert r_over.attributions[0].confidence == "EXACT"

        # Multi-member unit-inferred attribution: Alice entered 4 vs U1=2 (+2), Bob entered 2 vs U2=2 (0)
        r_multi = by_code["P_MULTI_OVER"]
        assert r_multi.discrepancy_type == "OVER"
        alice_attrs = [a for a in r_multi.attributions if a.member == "Alice"]
        assert len(alice_attrs) == 1
        assert alice_attrs[0].delta == 2
        assert alice_attrs[0].direction == "OVER"
        assert alice_attrs[0].confidence == "UNIT_INFERRED"
        assert not any(a.member == "Bob" and a.direction == "OVER" for a in r_multi.attributions)

        # Missing in PLM only
        r_no_plm = by_code["P_NO_PLM"]
        assert r_no_plm.discrepancy_type == "MISSING_IN_PLM"
        assert r_no_plm.overall_check == "NG"

        # Missing zero in CTTT: Alice owns UNIT_U1 (pure), whereas SHARED FORGOTTEN PIN is low-purity suspected
        r_zero_alice = by_code["P_MISSING_ZERO"]
        assert r_zero_alice.in_cttt is False
        assert r_zero_alice.discrepancy_type == "MISSING_ZERO"
        assert any(a.member == "Alice" and a.direction == "UNDER" for a in r_zero_alice.attributions)

        r_zero_shared = by_code["P_LOW_PURITY_ZERO"]
        assert r_zero_shared.in_cttt is False
        assert all(a.confidence == "SUSPECTED" for a in r_zero_shared.attributions)

        # Member scorecard checks:
        # Bob's P_REF_MISMATCH counts in suspected_count, NOT over_count or under_count!
        sum_map = {ms.member: ms for ms in report.member_summaries}
        bob = sum_map["Bob"]
        assert bob.over_count == 0
        assert bob.under_count == 0
        assert bob.suspected_count >= 1

        # Alice's missing_zero does NOT inflate under_total_qty!
        alice = sum_map["Alice"]
        assert alice.over_count == 2  # P_OVER_SINGLE (+2) and P_MULTI_OVER (+2)
        assert alice.over_total_qty == 4.0
        assert alice.missing_zero_count >= 1
        assert "P_MISSING_ZERO" in alice.part_codes
        assert alice.under_total_qty == 0.0

    def test_export_to_excel_creates_two_sheets(self, tmp_path: Path):
        bom_path = _build_synthetic_bom_workbook(tmp_path / "BOM_EXP.xlsx")
        report = analyze_bom_cttt_total(bom_path)
        out_path = export_cttt_total_analysis_to_excel(report, tmp_path / "summary.xlsx")
        assert out_path.exists()

        wb = openpyxl.load_workbook(out_path, read_only=True)
        try:
            assert wb.sheetnames == ["Tong_Hop_Phu_Trach", "Chi_Tiet_CTTT_Total"]
            ws1 = wb["Chi_Tiet_CTTT_Total"]
            ws2 = wb["Tong_Hop_Phu_Trach"]
            rows1 = list(ws1.iter_rows(values_only=True))
            rows2 = list(ws2.iter_rows(values_only=True))
            assert len(rows1) > 1
            assert len(rows2) > 1
            assert "Chot dung R3 3 cai" in str(rows1)
        finally:
            wb.close()

    def test_real_sample_bom_smoke(self):
        real_bom = Path(r"D:\Sandbox\pm_sosanhbom\sample_data\C3MAKO - Copy\BOM_110C3M3AK0.xlsm")
        if not real_bom.exists():
            pytest.skip("Sample BOM_110C3M3AK0.xlsm not available on this machine")
        report = analyze_bom_cttt_total(real_bom)
        assert report.kpi["total_cttt_parts"] > 1000
        assert report.has_plm is True
        assert report.has_r3 is True
        assert len(report.member_summaries) >= 5

    def test_save_col_k_explanations_updates_clears_and_preserves_other_cols(self, tmp_path: Path):
        bom_path = _build_synthetic_bom_workbook(tmp_path / "BOM_WRITE_K.xlsx")
        before = analyze_bom_cttt_total(bom_path)
        before_unexplained = before.kpi["unexplained_ng_count"]

        res = save_cttt_total_explanations_to_bom(
            bom_path,
            {
                "P_OVER_SINGLE": "Da chot R3=3 va PLM=3",
                "P_MULTI_OVER": "+2 cai nhap dup cum U1",
                "P_MISSING_ZERO": "Khong co trong CTTT_Total",
            },
        )
        assert res.error == ""
        assert res.updated_count == 2
        assert set(res.updated_codes) == {"P_OVER_SINGLE", "P_MULTI_OVER"}
        assert res.skipped_codes == ["P_MISSING_ZERO"]
        assert res.used_excel_com is False

        wb = openpyxl.load_workbook(bom_path, data_only=False)
        try:
            ws = wb["CTTT_Total"]
            assert ws["A2"].value == "P_OVER_SINGLE"
            assert ws["B2"].value == "=SUMIF(...)"
            assert ws["J2"].value == "Alice"
            assert ws["K2"].value == "Da chot R3=3 va PLM=3"
            assert ws["K2"].number_format == "@"
            assert ws["K3"].value == "+2 cai nhap dup cum U1"
            assert ws["K3"].data_type == "s"
        finally:
            wb.close()

        after = analyze_bom_cttt_total(bom_path)
        after_map = {r.part_code: r for r in after.rows}
        assert after_map["P_OVER_SINGLE"].explanation_col_k == "Da chot R3=3 va PLM=3"
        assert after_map["P_MULTI_OVER"].explanation_col_k == "+2 cai nhap dup cum U1"
        assert after.kpi["unexplained_ng_count"] == before_unexplained - 1

        # Clearing an existing Col K note clears the cell and increments unexplained NG back
        clear_res = save_cttt_total_explanations_to_bom(bom_path, {"P_MULTI_OVER": ""})
        assert clear_res.error == ""
        assert clear_res.updated_count == 1
        wb2 = openpyxl.load_workbook(bom_path, data_only=False)
        try:
            assert wb2["CTTT_Total"]["K3"].value is None
        finally:
            wb2.close()
        after_clear = analyze_bom_cttt_total(bom_path)
        assert after_clear.kpi["unexplained_ng_count"] == before_unexplained

    def test_save_col_k_legacy_9col_creates_header(self, tmp_path: Path):
        bom_path = tmp_path / "BOM_LEGACY_9COL.xlsx"
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "CTTT_Total"
        ws.append([
            "Row Labels", "Số lượng", "", "Check", "So Sánh SL R3",
            "KQ SS R3", "Giải thích Bên Sheet CTTT", "Tên linh kiện", "Phụ trách",
        ])
        ws.append(["PART_L1", 2, "", "NG", -1, "NG", "", "LEGACY PART", "Bob"])
        wb.save(bom_path)
        wb.close()

        res = save_cttt_total_explanations_to_bom(bom_path, {"PART_L1": "Bo sung giai thich cot K"})
        assert res.error == ""
        assert res.updated_count == 1
        assert res.col_k_index == 11

        wb_check = openpyxl.load_workbook(bom_path)
        try:
            ws_check = wb_check["CTTT_Total"]
            assert ws_check.cell(row=1, column=11).value == "Giải thích sai khác SL CTTT/R3/PLM"
            assert ws_check.cell(row=2, column=11).value == "Bo sung giai thich cot K"
        finally:
            wb_check.close()

    def test_save_col_k_missing_sheet_returns_error(self, tmp_path: Path):
        bom_path = tmp_path / "NO_CTTT_TOTAL.xlsx"
        wb = openpyxl.Workbook()
        wb.active.title = "CTTT"
        wb.save(bom_path)
        wb.close()

        res = save_cttt_total_explanations_to_bom(bom_path, {"P1": "Note"})
        assert res.error != ""
        assert res.updated_count == 0

    def test_save_col_k_real_xlsm_copy_smoke(self, tmp_path: Path):
        real_bom = Path(r"D:\Sandbox\pm_sosanhbom\sample_data\C3MAKO - Copy\BOM_110C3M3AK0.xlsm")
        if not real_bom.exists():
            pytest.skip("Sample BOM_110C3M3AK0.xlsm not available on this machine")
        tmp_xlsm = tmp_path / real_bom.name
        shutil.copy2(real_bom, tmp_xlsm)

        before = analyze_bom_cttt_total(tmp_xlsm)
        sample_row = next(r for r in before.rows if r.in_cttt and r.overall_check == "NG")
        res = save_cttt_total_explanations_to_bom(tmp_xlsm, {sample_row.part_code: "Test xlsm col K writeback"})
        assert res.error == ""
        assert res.updated_count == 1
        assert res.col_k_index == 11

        wb = openpyxl.load_workbook(tmp_xlsm, read_only=False, keep_vba=True)
        try:
            assert wb.vba_archive is not None
            assert wb["CTTT_Total"]["K1"].value == "Giải thích sai khác SL CTTT/R3/PLM"
        finally:
            wb.close()

        after = analyze_bom_cttt_total(tmp_xlsm)
        after_map = {r.part_code: r for r in after.rows}
        assert after_map[sample_row.part_code].explanation_col_k == "Test xlsm col K writeback"


class TestCtttTotalQuickViewDialog:
    """Offscreen Qt GUI tests for CtttTotalQuickViewDialog."""

    def teardown_method(self):
        get_i18n().set_language("vi")

    def test_dialog_load_filters_drilldown_member_actions_theme_and_i18n(self, qapp, tmp_path: Path):
        bom_path = _build_synthetic_bom_workbook(tmp_path / "BOM_UI.xlsx")
        dlg = CtttTotalQuickViewDialog(
            bom_path=bom_path,
            machine_bom_map={"TEST_MACHINE": bom_path},
            initial_machine="TEST_MACHINE",
        )
        try:
            report = _wait_for_report(qapp, dlg)
            assert report.kpi["ng_count"] >= 4
            assert dlg.parts_table.rowCount() > 0
            assert dlg.parts_table.horizontalHeader().sortIndicatorSection() == -1
            assert dlg.member_table.horizontalHeader().sortIndicatorSection() == -1

            # Filter search -> finds P_OVER_SINGLE and populates drilldown tables when selected
            dlg.txt_search.setText("P_OVER_SINGLE")
            qapp.processEvents()
            assert dlg.parts_table.rowCount() == 1
            assert dlg.parts_table.item(0, 0).text() == "P_OVER_SINGLE"
            dlg.parts_table.selectRow(0)
            qapp.processEvents()
            assert dlg.cttt_detail_table.rowCount() == 1
            assert dlg.ref_detail_table.rowCount() >= 2

            # Clear search, check Tab 2 Member Scorecard -> Filter in Tab 1 + Copy reminder
            dlg.txt_search.clear()
            dlg.main_tabs.setCurrentIndex(1)
            qapp.processEvents()
            assert dlg.member_table.rowCount() >= 3
            assert dlg.member_table.item(0, 0).text() == report.member_summaries[0].member

            # Find Alice row in member_table and select it
            alice_row = -1
            for r in range(dlg.member_table.rowCount()):
                if dlg.member_table.item(r, 0).text() == "Alice":
                    alice_row = r
                    break
            assert alice_row >= 0
            dlg.member_table.selectRow(alice_row)
            qapp.processEvents()
            assert dlg.member_parts_table.rowCount() >= 3

            # Copy reminder to clipboard
            dlg._on_copy_member_reminder()
            clip_text = QApplication.clipboard().text()
            assert "Alice" in clip_text
            assert "P_OVER_SINGLE" in clip_text

            # Jump from Tab 2 back to Tab 1 filtered by Alice
            dlg._on_filter_member_in_tab1()
            qapp.processEvents()
            assert dlg.main_tabs.currentIndex() == 0
            assert dlg.combo_member_filter.currentData() == "Alice"

            # Theme switch (Dark <-> Light) and Language switch (vi -> ja -> vi)
            tm = get_theme_manager()
            orig_theme = "dark" if tm.is_dark() else "light"
            try:
                dlg._on_theme_changed("dark" if orig_theme == "light" else "light")
                get_i18n().set_language("ja")
                qapp.processEvents()
                assert "CTTT_Total" in dlg.title_lbl.text()
            finally:
                dlg._on_theme_changed(orig_theme)
                get_i18n().set_language("vi")
                qapp.processEvents()
        finally:
            dlg.close()

        tm_after = get_theme_manager()
        cur_after = "dark" if tm_after.is_dark() else "light"
        dlg.deleteLater()
        qapp.processEvents()
        tm_after.theme_changed.emit(cur_after)
        qapp.processEvents()

    def test_inline_col_k_edit_save_and_discard(self, qapp, tmp_path: Path):
        bom_path = _build_synthetic_bom_workbook(tmp_path / "BOM_UI_EDIT_K.xlsx")
        dlg = CtttTotalQuickViewDialog(bom_path=bom_path)
        try:
            report = _wait_for_report(qapp, dlg)
            initial_unexplained = report.kpi["unexplained_ng_count"]

            # Show all parts including missing-zero so we can verify readonly vs editable flags
            all_idx = dlg.combo_status_filter.findData("all_with_zero")
            assert all_idx >= 0
            dlg.combo_status_filter.setCurrentIndex(all_idx)
            qapp.processEvents()

            row_multi = -1
            row_zero = -1
            for r in range(dlg.parts_table.rowCount()):
                code = dlg.parts_table.item(r, 0).text()
                if code == "P_MULTI_OVER":
                    row_multi = r
                elif code == "P_MISSING_ZERO":
                    row_zero = r
            assert row_multi >= 0
            assert row_zero >= 0

            # Cols 0..10 must NEVER be editable; Col 11 editable iff in_cttt is True
            for col_i in range(11):
                assert not (dlg.parts_table.item(row_multi, col_i).flags() & Qt.ItemFlag.ItemIsEditable)
            assert bool(dlg.parts_table.item(row_multi, 11).flags() & Qt.ItemFlag.ItemIsEditable)
            assert not (dlg.parts_table.item(row_zero, 11).flags() & Qt.ItemFlag.ItemIsEditable)

            # Edit Col 11 on P_MULTI_OVER -> Save enabled, Discard visible
            dlg.parts_table.item(row_multi, 11).setText("Xac nhan nhap dup tam")
            qapp.processEvents()
            assert dlg._pending_col_k_edits.get("P_MULTI_OVER") == "Xac nhan nhap dup tam"
            assert dlg.btn_save_col_k.isEnabled() is True
            assert dlg.btn_discard_col_k.isHidden() is False

            # Unsaved-edits close guard: choosing No keeps dialog open and preserves pending edits
            with patch.object(QMessageBox, "question", return_value=QMessageBox.StandardButton.No) as q_mock:
                dlg.close()
                qapp.processEvents()
                assert q_mock.called
                assert dlg._pending_col_k_edits.get("P_MULTI_OVER") == "Xac nhan nhap dup tam"

            # Discard reverts pending edits
            dlg._on_discard_col_k_clicked()
            qapp.processEvents()
            assert dlg._pending_col_k_edits == {}
            assert dlg.btn_save_col_k.isEnabled() is False
            assert dlg.btn_discard_col_k.isHidden() is True

            # Re-find row_multi (after re-render) and edit again, then save
            row_multi = next(
                r for r in range(dlg.parts_table.rowCount()) if dlg.parts_table.item(r, 0).text() == "P_MULTI_OVER"
            )
            dlg.parts_table.item(row_multi, 11).setText("Chot da sua SL U1")
            qapp.processEvents()

            saved_signals: list[object] = []
            dlg.col_k_saved.connect(saved_signals.append)
            with patch.object(QMessageBox, "information"), patch.object(QMessageBox, "warning"):
                dlg.btn_save_col_k.click()
                qapp.processEvents()

            assert len(saved_signals) == 1
            assert dlg._pending_col_k_edits == {}
            assert dlg.btn_save_col_k.isEnabled() is False
            assert dlg.report.kpi["unexplained_ng_count"] == initial_unexplained - 1

            # Verify persisted on disk
            re_report = analyze_bom_cttt_total(bom_path)
            re_map = {r.part_code: r for r in re_report.rows}
            assert re_map["P_MULTI_OVER"].explanation_col_k == "Chot da sua SL U1"
            assert re_report.kpi["unexplained_ng_count"] == initial_unexplained - 1

            # Verify Tab 2 member_parts_table shows saved Col K text and allows editing on in_cttt rows
            dlg.main_tabs.setCurrentIndex(1)
            qapp.processEvents()
            alice_row = next(
                r for r in range(dlg.member_table.rowCount()) if dlg.member_table.item(r, 0).text() == "Alice"
            )
            dlg.member_table.selectRow(alice_row)
            qapp.processEvents()

            mp_multi_row = next(
                r
                for r in range(dlg.member_parts_table.rowCount())
                if dlg.member_parts_table.item(r, 0).text() == "P_MULTI_OVER"
            )
            assert dlg.member_parts_table.item(mp_multi_row, 8).text() == "Chot da sua SL U1"
            assert bool(dlg.member_parts_table.item(mp_multi_row, 8).flags() & Qt.ItemFlag.ItemIsEditable)
            assert not (dlg.member_parts_table.item(mp_multi_row, 0).flags() & Qt.ItemFlag.ItemIsEditable)

            # Editing in Tab 2 stages pending edit and syncs to Tab 1
            dlg.member_parts_table.item(mp_multi_row, 8).setText("Sua tu Tab 2")
            qapp.processEvents()
            assert dlg._pending_col_k_edits.get("P_MULTI_OVER") == "Sua tu Tab 2"
            dlg.main_tabs.setCurrentIndex(0)
            qapp.processEvents()
            row_multi_after = next(
                r for r in range(dlg.parts_table.rowCount()) if dlg.parts_table.item(r, 0).text() == "P_MULTI_OVER"
            )
            assert dlg.parts_table.item(row_multi_after, 11).text() == "Sua tu Tab 2"
            dlg._on_discard_col_k_clicked()
            qapp.processEvents()
        finally:
            dlg._pending_col_k_edits.clear()
            dlg.close()


def test_plm_sheet_prefers_raw_item_id_over_trailing_part_code_formula(tmp_path: Path) -> None:
    """When PLM has both Col 3 'Item Id' values and uncached formula Col 18 'PART CODE', read Col 3."""
    wb = openpyxl.Workbook()
    ws_cttt = wb.active
    ws_cttt.title = "CTTT"
    ws_cttt.append(["Unit/Assy", "Trang", "Mã linh kiện", "Tên linh kiện", "Số lượng", "Tên người phụ trách"])
    ws_cttt.append(["Unit/Assy", "Trang", "Mã linh kiện", "Tên linh kiện", "Số lượng", "Tên người phụ trách"])
    ws_cttt.append(["U1", "01", "P_ITEM_01", "Part One", 2, "Alice"])

    ws_plm = wb.create_sheet("PLM")
    headers_plm = [
        "Level", "Item Type", "Item Id", "Has Children", "Quantity",
        "1st Parts", "2nd BOM Flag", "Occurrence Effectivities",
        "Item Revision Projects List", "Item Name", "Notice No",
        "Revision", "Item Rev Status", "So sánh ngược",
        "Giải thích", "Phụ trách", "Quản lý check", "PART CODE",
    ]
    ws_plm.append(headers_plm)
    ws_plm.append([0, "Parts", "TOP_MACH", True, 1, None, None, None, None, "Top", None, 1, "Released", None, None, None, None, None])
    ws_plm.append([1, "Parts", "P_ITEM_01", False, 2, None, False, None, None, "Part One", None, 1, "Released", None, None, None, None, None])

    ws_r3 = wb.create_sheet("R3")
    ws_r3.append(["Part Code", "Description", "Qty"])
    ws_r3.append(["P_ITEM_01", "Part One", 2])

    bom_path = tmp_path / "BOM_TEST.xlsm"
    wb.save(bom_path)
    wb.close()

    rep = analyze_bom_cttt_total(bom_path)
    row_map = {r.part_code: r for r in rep.rows}
    assert "P_ITEM_01" in row_map
    assert row_map["P_ITEM_01"].plm_qty == 2.0
    assert row_map["P_ITEM_01"].kq_plm == "OK"
    assert row_map["P_ITEM_01"].overall_check == "OK"
