"""Unit tests for Step 4 Kanban Status Board, Fast Search, Multi-Select Batch BOM & Form Mode."""

from __future__ import annotations

import zipfile
from pathlib import Path
from unittest.mock import MagicMock

import openpyxl
import pytest
from PyQt6.QtCore import Qt
from PyQt6.QtWidgets import QApplication, QMessageBox

from src.gui.leader_view import LeaderWorkspaceView


@pytest.fixture
def qapp() -> QApplication:
    app = QApplication.instance()
    if app is None:
        app = QApplication([])
    return app


def _make_plm_xlsx(path: Path, part_code: str = "302K901010", qty: float = 2.0) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append([
        "Home", "Level", "Item Type", "Item ID", "Has Children", "Quantity",
        "1st Parts", "2nd BOM Flag", "Occurrence Effectivities",
        "Item Revision Projects List", "Item Name", "Notice No", "Item Rev", "Item Rev Status",
    ])
    ws.append(["", "1", "Part", part_code, "False", f"{qty:.3f}", "", "", "", "", "BRACKET", "", "01", "Released"])
    wb.save(path)
    wb.close()


def _make_r3_xls(path: Path, part_code: str = "302K901010", qty: float = 2.0) -> None:
    lines = [
        "Dynamic List Display", "", "Multilevel BOM",
        *(f"Meta {i}" for i in range(4, 10)),
        "\tExplosion level\tItem Number\tItem cat.\tComponent number\tAsm\tRevLev\tMP Ind.\tObject description\tBulk\tQuantity\tUn",
        "",
        f"\t.1\t0010\tL\t{part_code}\t\t01\t\tBRACKET\t\t{qty:.3f}\tPC",
    ]
    path.write_bytes(("\r\n".join(lines) + "\r\n").encode("utf-16"))


def _make_member_xlsm(path: Path, part_code: str = "302K901010", qty: float = 2.0) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "CTTT"
    ws["Q2"] = "OK"
    ws.cell(row=2, column=1, value="SUB")
    ws.cell(row=2, column=3, value="MÃ LINH KIỆN")
    ws.cell(row=3, column=1, value="HONTAI")
    ws.cell(row=3, column=2, value="01")
    ws.cell(row=3, column=3, value=part_code)
    ws.cell(row=3, column=4, value="BRACKET")
    ws.cell(row=3, column=5, value=qty)
    wb.save(path)
    wb.close()


def _setup_three_machines(view: LeaderWorkspaceView, tmp_path: Path) -> tuple[Path, Path, Path]:
    step1 = view.step1_widget
    step1.model_combo.setCurrentText("LeoMFP")
    step1.machine_table.setRowCount(0)
    for code in ("T10C2B3NL1", "T10C2B3EU1", "T10C2B3US1"):
        step1._add_machine_row(code=code, model_name="LeoMFP")
    step1.sync_state_from_ui()

    dirs: list[Path] = []
    for idx, m in enumerate(view.state.machines):
        m_dir = tmp_path / "LeoMFP" / m.machine_code
        m_dir.mkdir(parents=True, exist_ok=True)
        m.folder_path = m_dir
        dirs.append(m_dir)

    # Machine 0 (T10C2B3NL1): already has BOM_T10C2B3NL1.xlsm
    (dirs[0] / "BOM_T10C2B3NL1.xlsm").write_bytes(b"EXISTING_BOM_DATA" * 100)
    _make_member_xlsm(dirs[0] / "phutrach_dummy.xlsx")
    (dirs[0] / "phutrach").mkdir(exist_ok=True)
    (dirs[0] / "phutrach_dummy.xlsx").rename(dirs[0] / "phutrach" / "Chinh_mecha1.1.xlsx")

    # Machine 1 (T10C2B3EU1): pending, ready with PLM + R3 + 2 member files
    _make_plm_xlsx(dirs[1] / "PLM_T10C2B3EU1.xlsx")
    _make_r3_xls(dirs[1] / "R3_T10C2B3EU1.xls")
    _make_member_xlsm(dirs[1] / "Chinh_mecha1.1.xlsx")
    _make_member_xlsm(dirs[1] / "Linh_mecha1.xlsx", part_code="302K902020")

    # Machine 2 (T10C2B3US1): pending, missing R3 (only PLM + 1 member file)
    _make_plm_xlsx(dirs[2] / "PLM_T10C2B3US1.xlsx")
    _make_member_xlsm(dirs[2] / "Chinh_mecha1.1.xlsx")

    return dirs[0], dirs[1], dirs[2]


class TestStep4KanbanSearchAndBatch:
    def test_kanban_overview_categorizes_pending_and_created(
        self, qapp: QApplication, tmp_path: Path
    ) -> None:
        view = LeaderWorkspaceView(base_dir=tmp_path)
        _setup_three_machines(view, tmp_path)
        step4 = view.step4_widget
        step4.sync_machine_combo()

        pending_codes = [c.status.machine_code for c in step4._kanban_pending_cards]
        created_codes = [c.status.machine_code for c in step4._kanban_created_cards]
        assert pending_codes == ["T10C2B3EU1", "T10C2B3US1"]
        assert created_codes == ["T10C2B3NL1"]

        eu_card = step4._kanban_cards_by_code["T10C2B3EU1"]
        assert eu_card.status.has_plm is True
        assert eu_card.status.has_r3 is True
        assert eu_card.status.member_count == 2

        us_card = step4._kanban_cards_by_code["T10C2B3US1"]
        assert us_card.status.has_plm is True
        assert us_card.status.has_r3 is False

    def test_live_search_filters_kanban_and_combo_has_completer(
        self, qapp: QApplication, tmp_path: Path
    ) -> None:
        view = LeaderWorkspaceView(base_dir=tmp_path)
        _setup_three_machines(view, tmp_path)
        step4 = view.step4_widget
        step4.sync_machine_combo()

        # Searchable combo_active_machine with MatchContains completer
        completer = step4.combo_active_machine.completer()
        assert completer is not None
        assert completer.filterMode() == Qt.MatchFlag.MatchContains

        # Filter Kanban by 'EU1'
        step4.edit_bom_search.setText("eu1")
        assert step4._kanban_cards_by_code["T10C2B3EU1"].isHidden() is False
        assert step4._kanban_cards_by_code["T10C2B3US1"].isHidden() is True
        assert step4._kanban_cards_by_code["T10C2B3NL1"].isHidden() is True

        # Clear search -> all visible again
        step4.edit_bom_search.clear()
        assert step4._kanban_cards_by_code["T10C2B3US1"].isHidden() is False
        assert step4._kanban_cards_by_code["T10C2B3NL1"].isHidden() is False

    def test_selection_buttons_card_click_and_quick_open(
        self, qapp: QApplication, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        view = LeaderWorkspaceView(base_dir=tmp_path)
        d0, d1, _ = _setup_three_machines(view, tmp_path)
        step4 = view.step4_widget
        step4.sync_machine_combo()

        step4._select_missing_bom_machines()
        assert step4.get_selected_machine_codes() == ["T10C2B3EU1", "T10C2B3US1"]

        step4._select_all_machines()
        assert step4.get_selected_machine_codes() == ["T10C2B3NL1", "T10C2B3EU1", "T10C2B3US1"]

        step4._deselect_all_machines()
        assert step4.get_selected_machine_codes() == []

        # Clicking card activates machine in combo_active_machine
        step4._on_kanban_card_clicked("T10C2B3EU1")
        assert step4.combo_active_machine.currentText() == "T10C2B3EU1"

        # Quick open BOM & Folder actions
        opened_paths: list[str] = []
        monkeypatch.setattr(step4, "_launch_os_path", lambda p: opened_paths.append(str(p)))
        step4._open_bom_for_machine("T10C2B3NL1")
        step4._open_folder_for_machine("T10C2B3EU1")
        assert str(d0 / "BOM_T10C2B3NL1.xlsm") in opened_paths
        assert str(d1) in opened_paths

    def test_form_mode_default_legacy_and_batch_execution_skips_missing_inputs(
        self, qapp: QApplication, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        monkeypatch.setenv("SSBOM_DISABLE_EXCEL_COM", "1")
        monkeypatch.setattr("src.reporting.form_ssbom_builder.is_unc_path_accessible", lambda *a, **k: False)

        info_msgs: list[str] = []
        monkeypatch.setattr(QMessageBox, "information", lambda p, t, m: info_msgs.append(m))
        # Prompt for overwrite -> choose No ("Only Create Missing")
        monkeypatch.setattr(
            QMessageBox,
            "question",
            lambda *a, **k: QMessageBox.StandardButton.No,
        )

        view = LeaderWorkspaceView(base_dir=tmp_path)
        d0, d1, d2 = _setup_three_machines(view, tmp_path)
        step4 = view.step4_widget
        step4.sync_machine_combo()

        # Default form mode MUST be legacy_form_ssbom
        assert step4.radio_form_legacy.isChecked() is True
        assert step4.get_selected_form_mode() == "legacy_form_ssbom"

        # Switch to modern_python for ultra-fast multi-machine batch verification, then test legacy on single
        step4.radio_form_modern.setChecked(True)
        assert step4.get_selected_form_mode() == "modern_python"

        # Select all 3 machines:
        # - T10C2B3NL1 has existing BOM -> skipped because user answered No (Only Create Missing)
        # - T10C2B3EU1 has PLM + R3 + 2 PT -> created!
        # - T10C2B3US1 is missing R3 -> skipped with missing-input error in summary!
        step4._select_all_machines()
        summary = step4.execute_batch_master_bom(run_async=False)

        assert summary is not None
        assert "T10C2B3EU1" in summary["ok"]
        assert "T10C2B3NL1" in summary["skipped"]
        assert any(item[0] == "T10C2B3US1" for item in summary["errors"])
        assert (d1 / "BOM_T10C2B3EU1.xlsm").exists()
        assert not (d2 / "BOM_T10C2B3US1.xlsm").exists()

        # Kanban automatically refreshed: T10C2B3EU1 moved to Created column!
        created_codes = [c.status.machine_code for c in step4._kanban_created_cards]
        assert "T10C2B3NL1" in created_codes
        assert "T10C2B3EU1" in created_codes

        # Now switch back to legacy_form_ssbom, add missing R3 for T10C2B3US1, select only US1, and run!
        _make_r3_xls(d2 / "R3_T10C2B3US1.xls")
        step4.radio_form_legacy.setChecked(True)
        step4.refresh_kanban_board()
        step4._deselect_all_machines()
        step4._kanban_cards_by_code["T10C2B3US1"].chk_select.setChecked(True)

        summary_legacy = step4.execute_batch_master_bom(run_async=False)
        assert summary_legacy is not None
        assert summary_legacy["ok"] == ["T10C2B3US1"]
        us_bom = d2 / "BOM_T10C2B3US1.xlsm"
        assert us_bom.exists()
        with zipfile.ZipFile(us_bom, "r") as zf:
            assert "xl/vbaProject.bin" in zf.namelist()
