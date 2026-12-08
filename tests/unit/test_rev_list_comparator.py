"""Unit and GUI tests for Design Rev List importer, R3 RevLev comparator & Rev_List injector."""

from __future__ import annotations

from pathlib import Path
import time
from unittest.mock import patch

import openpyxl
import pytest
from PyQt6.QtWidgets import QApplication, QMessageBox

from src.core.rev_list_comparator import (
    REV_LIST_SHEET_NAME,
    _rgb_to_excel_bgr,
    compare_r3_vs_rev_list,
    export_rev_compare_to_excel,
    inject_rev_list_batch,
    inject_rev_list_sheet_into_bom,
    match_machine_column,
    normalize_part_code,
    normalize_rev_value,
    parse_rev_list_workbook,
)
from src.gui.rev_list_compare_dialog import RevListCompareDialog
from src.gui.styles import get_theme_manager
from src.ui.i18n import get_i18n


@pytest.fixture
def qapp() -> QApplication:
    app = QApplication.instance()
    if app is None:
        app = QApplication([])
    return app


def _wait_for_compare_report(app: QApplication, dlg: RevListCompareDialog, timeout_ms: int = 8000):
    deadline = time.monotonic() + (timeout_ms / 1000.0)
    while dlg.report is None and time.monotonic() < deadline:
        app.processEvents()
        time.sleep(0.02)
    app.processEvents()
    assert dlg.report is not None, "Timed out waiting for RevListCompareDialog compare worker"
    return dlg.report


def _make_rev_list_xlsx(path: Path) -> Path:
    """Create a realistic DMT Design Rev List workbook matching Leo DMT Rev List structure."""
    wb = openpyxl.Workbook()

    ws_hist = wb.active
    ws_hist.title = "改訂履歴"
    ws_hist.append([])
    ws_hist.append([])
    ws_hist.append(["", "Sample DMT Rev List"])
    ws_hist.append(["", "改訂日付", "Ver", "担当", "変更内容"])
    ws_hist.append(["", "2026-11-18", "02", "Onishi", "Update DMT rev"])

    ws_body = wb.create_sheet("Leo 本体")
    ws_body.append(["", "Rev02 2026/11/18", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "数量"])
    ws_body.append(["", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "0C21", "0C2D"])
    ws_body.append([
        "", "ユニット", "No.", "品番", "品名",
        "先行\n組立\nRev", "本生産\nRev", "", "備考", "先行生産\nリワーク要否",
        "差異", "確認者", "完了", "", "", "", "", "",
        "T10C213NL1", "T10C2D9JP1",
    ])
    body_rows = [
        # OK: 01 vs R3 int 1
        ["", "02_FRAME", 1, "P_OK_NUM", "BRACKET OK", "01", "01", 0, "Normal", "", "", "Alice TK", "完了", None, None, None, None, None, 1, 1],
        # Alpha rev OK: AA vs AA
        ["", "02_FRAME", 2, "P_OK_ALPHA", "LABEL ALPHA", "AA", "AA", 0, "", "", "", "Alice TK", "完了", None, None, None, None, None, 1, 1],
        # Pre != Main: pre=03, main=04 (R3 has 4 -> OK under main, NG under pre)
        ["", "04_ENCL", 3, "P_PRE_DIFF", "COVER REAR P", "03", "04", 1, "ECN diff", "〇", "1", "Bob TK", "完了", None, None, None, None, None, 1, 0],
        # NG Older on R3: design=05, R3=3
        ["", "04_ENCL", 4, "P_NG_OLD", "HOUSING OLD R3", "05", "05", 0, "", "", "", "Bob TK", "完了", None, None, None, None, None, 2, 2],
        # NG Newer on R3: design=02, R3=4
        ["", "06_FEED", 5, "P_NG_NEW", "ROLLER NEW R3", "02", "02", 0, "", "", "", "Hung", "完了", None, None, None, None, None, 1, 1],
        # R3 blank rev
        ["", "06_FEED", 6, "P_R3_BLANK", "SENSOR NO REV", "01", "01", 0, "", "", "", "Hung", "完了", None, None, None, None, None, 1, 1],
        # Blank design rev
        ["", "19_LSU", 7, "P_TK_BLANK", "MIRROR NO TK", "", "", 0, "", "", "", "Murase", "完了", None, None, None, None, None, 1, 1],
        # Only in Rev List (missing in R3)
        ["", "19_LSU", 8, "P_ONLY_REVLIST", "NEW DMT PART", "01", "01", 0, "DMT new", "", "", "Murase", "完了", None, None, None, None, None, 1, 0],
        # Machine-2 only part (qty=0 for T10C213NL1, qty=1 for T10C2D9JP1)
        ["", "45_PWB", 9, "P_M2_ONLY", "FAN M2 ONLY", "02", "02", 0, "", "", "", "Toan", "完了", None, None, None, None, None, 0, 1],
    ]
    for r in body_rows:
        ws_body.append(r)

    ws_pack = wb.create_sheet("梱包")
    ws_pack.append(["", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "数量"])
    ws_pack.append(["", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "0C21", "0C2D"])
    ws_pack.append([
        "", "ユニット", "No.", "品番", "品名",
        "先行\n組立\nRev", "本生産\nRev", "数量", "備考", "リワーク",
        "差異", "確認者", "完了", "", "", "", "", "",
        "T10C213NL1", "T10C2D9JP1",
    ])
    ws_pack.append(["", "", 1, "P_PACK_OK", "PAD BOTTOM", "01", "01", "", "", "否", "", "Maruyama", "", None, None, None, None, None, 1, 1])

    # Must be skipped by default because of `統合済`
    ws_int = wb.create_sheet("EI（統合済）")
    ws_int.append(["", "No", "Unit", "品番", "品名", "先行組立 Rev", "本生産 Rev"])
    ws_int.append(["", 1, "PF", "P_SKIPPED_INT", "SHOULD SKIP", "09", "09"])

    wb.save(path)
    wb.close()
    return path


def _make_bom_xlsx(path: Path, machine_code: str = "110C213NL1", include_m2_only: bool = False) -> Path:
    """Create a realistic CS12 R3 + CTTT BOM workbook for testing comparison and sheet injection."""
    wb = openpyxl.Workbook()
    ws_cttt = wb.active
    ws_cttt.title = "CTTT"
    ws_cttt.append([])
    ws_cttt.append(["Sub", "Trang", "Mã linh kiện", "Tên linh kiện", "Số lượng", "Phụ trách"])
    ws_cttt.append(["04_ENCL", "1", "P_NG_OLD", "HOUSING OLD R3", 2, "Nguyen Van A"])

    ws_r3 = wb.create_sheet("R3")
    ws_r3.append(["Dynamic List Display"])
    ws_r3.append([])
    ws_r3.append(["Material", None, None, None, None, machine_code])
    for _ in range(4, 10):
        ws_r3.append([])
    ws_r3.append(["", "Plnt", "Lev", "Item", "Component no.", "", "RevLev", "Object description", "Qty", "  Quantity", "Un"])
    ws_r3.append([])
    r3_rows = [
        ["", 2200, ".1", 10, "P_OK_NUM", "", 1, "BRACKET OK", 1, 1, "PC"],
        ["", 2200, ".1", 20, "P_OK_ALPHA", "", "aa", "LABEL ALPHA", 1, 1, "PC"],
        ["", 2200, ".1", 30, "P_PRE_DIFF", "", 4, "COVER REAR P", 1, 1, "PC"],
        ["", 2200, ".1", 40, "P_NG_OLD", "", 3, "HOUSING OLD R3", 2, 2, "PC"],
        ["", 2200, ".1", 50, "P_NG_NEW", "", "4", "ROLLER NEW R3", 1, 1, "PC"],
        ["", 2200, ".1", 60, "P_R3_BLANK", "", None, "SENSOR NO REV", 1, 1, "PC"],
        ["", 2200, ".1", 70, "P_TK_BLANK", "", 1, "MIRROR NO TK", 1, 1, "PC"],
        ["", 2200, ".1", 80, "P_PACK_OK", "", 1, "PAD BOTTOM", 1, 1, "PC"],
        ["", 2200, ".1", 90, "P_ONLY_IN_R3", "", 2, "EXTRA SAP PART", 1, 1, "PC"],
    ]
    if include_m2_only:
        r3_rows.append(["", 2200, ".1", 100, "P_M2_ONLY", "", 2, "FAN M2 ONLY", 1, 1, "PC"])
    for r in r3_rows:
        ws_r3.append(r)

    wb.save(path)
    wb.close()
    return path


class TestRevListComparatorCore:
    """Core logic tests for Rev List parsing, matching, R3 comparison, and sheet injection."""

    def test_normalization_and_machine_matching_helpers(self):
        assert normalize_part_code("  302rv24910 ") == "302RV24910"
        assert normalize_rev_value(1) == "01"
        assert normalize_rev_value(0) == "00"
        assert normalize_rev_value(13) == "13"
        assert normalize_rev_value("4.0") == "04"
        assert normalize_rev_value("aa") == "AA"
        assert normalize_rev_value("-") == ""
        assert normalize_rev_value(None) == ""

        cols = ["T10C213NL1", "T10C2D9JP1", "T10C2F2US1"]
        assert match_machine_column("110C213NL1", cols) == "T10C213NL1"
        assert match_machine_column("T10C2D9JP1", cols) == "T10C2D9JP1"
        assert match_machine_column("999C213NL1", cols) == "T10C213NL1"
        # Ambiguous suffix rejected (when no exact or 110<->T10 match exists)
        assert match_machine_column("999C999999", ["T10C999999", "T20C999999"]) is None

        # Excel COM uses 24-bit BGR (0xBBGGRR) rather than RGB
        assert _rgb_to_excel_bgr("FEE2E2") == 0xE2E2FE
        assert _rgb_to_excel_bgr("FEF3C7") == 0xC7F3FE
        assert _rgb_to_excel_bgr("DCFCE7") == 0xE7FCDC
        assert _rgb_to_excel_bgr("991B1B") == 0x1B1B99

    def test_real_attached_rev_list_smoke(self):
        real_rev = Path(
            r"C:\Users\tvn183660\.gemini\antigravity\brain\67e774b6-d815-4bc7-a0e8-08ba3c3d05cf\.user_uploaded\media_1795078692399_8a79f955.xlsx"
        )
        if not real_rev.exists():
            pytest.skip("Attached Leo DMT Rev List sample not available")

        parsed = parse_rev_list_workbook(real_rev)
        assert parsed.metadata.version == "02"
        assert parsed.metadata.loaded_sheets == ["Leo 本体", "梱包"]
        assert "EI（統合済）" in parsed.metadata.all_data_sheets
        assert len(parsed.metadata.machine_columns) == 19
        assert parsed.items_by_code["302P245012"].has_rev_conflict is True
        assert parsed.items_by_code["7NXSG2A241++H01"].design_rev_main == "01"
        assert parsed.items_by_code["31C1804020"].pre_diff_main is True

    def test_compare_main_vs_pre_and_machine_scoping(self, tmp_path: Path):
        rev_p = _make_rev_list_xlsx(tmp_path / "Leo_Rev.xlsx")
        bom_p = _make_bom_xlsx(tmp_path / "BOM_110C213NL1.xlsx", machine_code="110C213NL1")

        # Default: mode='main', filter_by_machine=True
        rep_main = compare_r3_vs_rev_list(bom_p, rev_p, rev_mode="main", filter_by_machine=True)
        assert rep_main.matched_machine_col == "T10C213NL1"
        by_code = {r.part_code: r for r in rep_main.rows}

        # P_SKIPPED_INT from EI（統合済） must be excluded, and P_M2_ONLY (qty=0 for T10C213NL1) excluded
        assert "P_SKIPPED_INT" not in by_code
        assert "P_M2_ONLY" not in by_code
        assert by_code["P_PACK_OK"].status == "OK"
        assert by_code["P_OK_NUM"].status == "OK"
        assert by_code["P_OK_ALPHA"].status == "OK"
        assert by_code["P_PRE_DIFF"].status == "OK"
        assert by_code["P_NG_OLD"].status == "NG_REV_MISMATCH"
        assert by_code["P_NG_OLD"].delta_kind == "r3_older"
        assert by_code["P_NG_OLD"].cttt_members == "Nguyen Van A"
        assert by_code["P_NG_NEW"].status == "NG_REV_MISMATCH"
        assert by_code["P_NG_NEW"].delta_kind == "r3_newer"
        assert by_code["P_R3_BLANK"].status == "NG_R3_REV_BLANK"
        assert by_code["P_TK_BLANK"].status == "BLANK_DESIGN_REV"
        assert by_code["P_ONLY_REVLIST"].status == "ONLY_IN_REV_LIST"
        assert by_code["P_ONLY_IN_R3"].status == "ONLY_IN_R3"

        # Switching to rev_mode='pre' flips P_PRE_DIFF (03 != R3 04) to NG_REV_MISMATCH
        rep_pre = compare_r3_vs_rev_list(bom_p, rev_p, rev_mode="pre", filter_by_machine=True)
        pre_by_code = {r.part_code: r for r in rep_pre.rows}
        assert pre_by_code["P_PRE_DIFF"].target_design_rev == "03"
        assert pre_by_code["P_PRE_DIFF"].status == "NG_REV_MISMATCH"
        assert pre_by_code["P_PRE_DIFF"].delta_kind == "r3_newer"

        # Unfiltered includes P_M2_ONLY
        rep_all = compare_r3_vs_rev_list(bom_p, rev_p, rev_mode="main", filter_by_machine=False)
        assert any(r.part_code == "P_M2_ONLY" for r in rep_all.rows)

    def test_inject_rev_list_sheet_and_batch_and_export(self, tmp_path: Path, monkeypatch):
        monkeypatch.setenv("SSBOM_DISABLE_EXCEL_COM", "1")
        rev_p = _make_rev_list_xlsx(tmp_path / "Leo_Rev.xlsx")
        bom1 = _make_bom_xlsx(tmp_path / "BOM_110C213NL1.xlsx", machine_code="110C213NL1", include_m2_only=False)
        bom2 = _make_bom_xlsx(tmp_path / "BOM_110C2D9JP1.xlsx", machine_code="110C2D9JP1", include_m2_only=True)

        # Single inject & idempotent overwrite
        res1 = inject_rev_list_sheet_into_bom(bom1, rev_p, rev_mode="main", filter_by_machine=True)
        assert res1.error == ""
        assert res1.rows_written == 9
        res1_again = inject_rev_list_sheet_into_bom(bom1, rev_p, rev_mode="pre", filter_by_machine=True)
        assert res1_again.error == ""

        wb = openpyxl.load_workbook(bom1, data_only=False)
        try:
            assert wb.sheetnames.count(REV_LIST_SHEET_NAME) == 1
            ws = wb[REV_LIST_SHEET_NAME]
            assert ws["D4"].value == "Mã Linh Kiện (品番)"
            # Verify aligned Row 2 KPI labels & formulas
            assert ws["C2"].value == "Tổng mã:"
            assert "COUNTA(D5:D" in str(ws["D2"].value)
            assert ws["E2"].value == "OK:"
            assert 'COUNTIF(K5:K' in str(ws["F2"].value)
            assert ws["G2"].value == "NG Rev:"
            assert 'NG*' in str(ws["H2"].value)
            assert ws["I2"].value == "Thiếu R3:"
            assert 'Thiếu trên R3' in str(ws["J2"].value)
            # Verify live R3 lookup & fallback/comparison formulas
            assert str(ws["I5"].value) == '=IF(G5<>"",G5,H5)'
            assert "INDEX(R3!$G$12:$G$" in str(ws["J5"].value)
            assert "MATCH(D5,R3!$E$12:$E$" in str(ws["J5"].value)
            assert 'UPPER(TEXT(I5,"00"))=UPPER(TEXT(J5,"00"))' in str(ws["K5"].value)
            # Verify 15-col layout & dynamic CTTT PIC INDEX/MATCH formula in Col L
            assert ws["L4"].value == "Người Phụ Trách (CTTT)"
            assert ws["M4"].value == "Khác Tiên Hành / Chính"
            assert ws["N4"].value == "Xác Nhận TK (確認者)"
            assert ws["O4"].value == "Ghi Chú (備考 / Rework)"
            assert "INDEX(CTTT!$F$3:$F$" in str(ws["L5"].value)
            assert "MATCH(D5,CTTT!$C$3:$C$" in str(ws["L5"].value)
            assert str(ws.auto_filter.ref).startswith("A4:O")
        finally:
            wb.close()

        # Batch inject uses per-BOM machine column filtering
        batch_res = inject_rev_list_batch([bom1, bom2], rev_p, rev_mode="main", filter_by_machine=True)
        assert len(batch_res) == 2
        assert batch_res[0].matched_machine_col == "T10C213NL1"
        assert batch_res[1].matched_machine_col == "T10C2D9JP1"

        # Standalone Excel export
        rep = compare_r3_vs_rev_list(bom1, rev_p)
        exp_path = export_rev_compare_to_excel(rep, tmp_path / "rev_summary.xlsx")
        assert exp_path.exists()
        wb_exp = openpyxl.load_workbook(exp_path, read_only=True)
        try:
            assert wb_exp.sheetnames == ["Tong_Hop_Unit_Rev", "Chi_Tiet_So_Sanh_Rev"]
        finally:
            wb_exp.close()

    def test_virgo_legacy_rev_list_format_with_item_text_and_single_rev(self, tmp_path: Path):
        rev_p = tmp_path / "Virgo_Rev_LIST_Ver1.1.xlsx"
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "REV list"
        ws.append(["Virgo Rev. LIST Ver1.1"])
        ws.append(["UNIT", "区分", "品目テキスト", "品番", "REV", "共通使用", "手配先", "ベンダー", "2YJ", "Ghi chú"])
        ws.append(["ENCLOSURE", "樹脂_A", "COVER REAR", "302YJ04510", "02", "Virgo共通", "KDTVN", "CHEE YUEN VN", 1, "OK check"])
        ws.append(["ENCLOSURE", "樹脂_B", "COVER TOP REAR 250", "302YJ04520", "03", "Virgo専用", "KDTVN", "CHEE YUEN VN", 1, "Old rev test"])
        wb.save(rev_p)
        wb.close()

        bom_p = tmp_path / "BOM_110C3M3AK0.xlsx"
        wb_bom = openpyxl.Workbook()
        ws_ct = wb_bom.active
        ws_ct.title = "CTTT"
        ws_ct.append([])
        ws_ct.append(["Sub", "Trang", "Mã linh kiện", "Tên linh kiện", "Số lượng", "Phụ trách"])
        ws_ct.append(["ENCLOSURE", "1", "302YJ04510", "COVER REAR", 1, "Viet"])
        ws_ct.append(["ENCLOSURE", "2", "302YJ04520", "COVER TOP REAR 250", 1, "THAI"])

        ws_r3 = wb_bom.create_sheet("R3")
        ws_r3.append(["Material", "110C3M3AK0"])
        for _ in range(8):
            ws_r3.append([])
        ws_r3.append(["", "Plnt", "Lev", "Item", "Component no.", "", "RevLev", "Object description", "Qty", "  Quantity", "Un"])
        ws_r3.append([])
        ws_r3.append(["", 2200, ".1", 10, "302YJ04510", "", 2, "COVER REAR", 1, 1, "PC"])
        ws_r3.append(["", 2200, ".1", 20, "302YJ04520", "", 1, "COVER TOP REAR 250", 1, 1, "PC"])
        wb_bom.save(bom_p)
        wb_bom.close()

        parsed = parse_rev_list_workbook(rev_p)
        assert parsed.items_by_code["302YJ04510"].part_name == "COVER REAR"
        assert parsed.items_by_code["302YJ04510"].design_rev_main == "02"
        assert parsed.items_by_code["302YJ04510"].design_rev_pre == "02"
        assert parsed.items_by_code["302YJ04510"].notes == "OK check"

        rep = compare_r3_vs_rev_list(bom_p, rev_p, rev_mode="main", filter_by_machine=False)
        by_code = {r.part_code: r for r in rep.rows}
        assert by_code["302YJ04510"].status == "OK"
        assert by_code["302YJ04510"].cttt_members == "Viet"
        assert by_code["302YJ04520"].status == "NG_REV_MISMATCH"
        assert by_code["302YJ04520"].delta_kind == "r3_older"
        assert by_code["302YJ04520"].cttt_members == "THAI"


class TestRevListCompareDialog:
    """Offscreen Qt GUI tests for RevListCompareDialog."""

    def teardown_method(self):
        get_i18n().set_language("vi")

    def test_dialog_compare_filter_inject_theme_and_i18n(self, qapp, tmp_path: Path, monkeypatch):
        monkeypatch.setenv("SSBOM_DISABLE_EXCEL_COM", "1")
        rev_p = _make_rev_list_xlsx(tmp_path / "Leo_Rev.xlsx")
        bom_p = _make_bom_xlsx(tmp_path / "BOM_110C213NL1.xlsx", machine_code="110C213NL1")

        dlg = RevListCompareDialog(
            bom_path=bom_p,
            rev_list_path=rev_p,
            machine_bom_map={"110C213NL1": bom_p},
            initial_machine="110C213NL1",
        )
        try:
            rep = _wait_for_compare_report(qapp, dlg)
            assert rep.kpi["total_rev_list"] == 9
            assert dlg.compare_table.columnCount() == 12
            assert dlg.compare_table.rowCount() == 9
            assert dlg.compare_table.horizontalHeader().sortIndicatorSection() == -1
            assert dlg.compare_table.item(0, 0).text() in ("P_NG_OLD", "P_NG_NEW", "P_R3_BLANK")
            assert "★" in dlg.compare_table.horizontalHeaderItem(5).text()
            assert "★" not in dlg.compare_table.horizontalHeaderItem(4).text()

            # Filter search -> single matching row
            dlg.txt_search.setText("P_NG_OLD")
            qapp.processEvents()
            assert dlg.compare_table.rowCount() == 1
            dlg.txt_search.clear()

            # Switch to 'pre' mode -> recomputes KPI & moves ★ marker to 先行組立 Rev
            dlg.combo_rev_mode.setCurrentIndex(1)
            deadline = time.monotonic() + 5.0
            while dlg.report.rev_mode != "pre" and time.monotonic() < deadline:
                qapp.processEvents()
                time.sleep(0.02)
            assert dlg.report.rev_mode == "pre"
            assert dlg.report.kpi["ng"] == rep.kpi["ng"] + 1
            assert "★" in dlg.compare_table.horizontalHeaderItem(4).text()
            assert "★" not in dlg.compare_table.horizontalHeaderItem(5).text()

            # Toggle machine column filter off -> shows P_M2_ONLY too
            dlg.chk_filter_machine.setChecked(False)
            deadline = time.monotonic() + 5.0
            while dlg.report.kpi["total_rev_list"] != 10 and time.monotonic() < deadline:
                qapp.processEvents()
                time.sleep(0.02)
            assert dlg.report.kpi["total_rev_list"] == 10

            # Trigger sheet injection from button
            injected_events: list[tuple[str, int]] = []
            dlg.sheet_injected.connect(lambda p, n: injected_events.append((p, n)))
            with patch.object(QMessageBox, "question", return_value=QMessageBox.StandardButton.Yes), \
                 patch.object(QMessageBox, "information"):
                dlg._on_inject_current_bom()
                deadline = time.monotonic() + 6.0
                while not injected_events and time.monotonic() < deadline:
                    qapp.processEvents()
                    time.sleep(0.02)
            assert len(injected_events) == 1
            assert injected_events[0][1] == 10

            # Theme & i18n parity
            tm = get_theme_manager()
            orig_theme = "dark" if tm.is_dark() else "light"
            try:
                dlg._on_theme_changed("dark" if orig_theme == "light" else "light")
                get_i18n().set_language("ja")
                qapp.processEvents()
                assert "Rev" in dlg.title_lbl.text()
            finally:
                dlg._on_theme_changed(orig_theme)
                get_i18n().set_language("vi")
                qapp.processEvents()
        finally:
            dlg.close()


def test_excel_com_rev_sheet_keeps_formula_cols_unquoted_and_rebuilds_on_app(tmp_path: Path):
    """Formula cols (I/J) must not get '@' text format and CalculateFullRebuild runs on Excel app."""
    from unittest.mock import MagicMock

    from src.core.rev_list_comparator import _build_sheet_formula_rows, _populate_rev_sheet_via_excel_com

    rev_p = _make_rev_list_xlsx(tmp_path / "Leo_Rev.xlsx")
    bom_p = _make_bom_xlsx(tmp_path / "BOM_110C213NL1.xlsx", machine_code="110C213NL1")
    report = compare_r3_vs_rev_list(bom_p, rev_p)
    grid = _build_sheet_formula_rows(report)

    recorded_ranges: dict[str, MagicMock] = {}

    def make_range(addr: str) -> MagicMock:
        rng = MagicMock()
        rng.NumberFormat = "General"
        recorded_ranges[addr] = rng
        return rng

    ws_mock = MagicMock()
    ws_mock.Name = "R3"
    ws_mock.Range.side_effect = make_range

    wb_mock = MagicMock()
    wb_mock.Worksheets = [ws_mock]
    wb_mock.Worksheets_add_result = ws_mock
    ws_list = MagicMock()
    ws_list.__iter__ = lambda self: iter([ws_mock])
    ws_list.Count = 1
    ws_list.Add.return_value = ws_mock
    wb_mock.Worksheets = ws_list

    excel_mock = MagicMock()
    excel_mock.Workbooks.Open.return_value = wb_mock

    _populate_rev_sheet_via_excel_com(excel_mock, report, grid)

    excel_mock.CalculateFullRebuild.assert_called_once()
    assert not wb_mock.CalculateFullRebuild.called
    for col in ("D", "G", "H"):
        assert any(k.startswith(f"{col}5:{col}") and v.NumberFormat == "@" for k, v in recorded_ranges.items())
    for formula_col in ("I", "J", "K", "L"):
        assert not any(k.startswith(f"{formula_col}5:") and v.NumberFormat == "@" for k, v in recorded_ranges.items())
