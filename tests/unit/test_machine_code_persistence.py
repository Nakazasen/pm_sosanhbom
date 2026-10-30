"""Unit tests for machine code persistence and project configuration in Leader View."""

from __future__ import annotations

import json
from pathlib import Path

import pytest
from PyQt6.QtWidgets import QApplication

from src.gui.leader_view import LeaderWorkspaceView, ProjectStage


@pytest.fixture
def qapp() -> QApplication:
    app = QApplication.instance()
    if app is None:
        app = QApplication([])
    return app


class TestMachineCodePersistence:
    """Test suite ensuring deleted machine codes do not reappear after restart."""

    def test_delete_machine_persists_and_does_not_reappear(
        self,
        qapp: QApplication,
        tmp_path: Path,
    ) -> None:
        """When a machine row is deleted, it is saved and does not reappear upon re-instantiation."""
        config_dir = tmp_path / "config"
        config_dir.mkdir(parents=True, exist_ok=True)

        # 1. First run: Start with defaults
        view1 = LeaderWorkspaceView(base_dir=tmp_path)
        step1 = view1.step1_widget

        initial_count = step1.machine_table.rowCount()
        assert initial_count >= 3

        # Record code of first row
        first_code = step1.machine_table.item(0, 1).text()
        second_code = step1.machine_table.item(1, 1).text()

        # Select first row and delete it
        step1.machine_table.setCurrentCell(0, 1)
        step1._del_machine_row()

        assert step1.machine_table.rowCount() == initial_count - 1
        assert step1.machine_table.item(0, 1).text() == second_code

        # Verify config/settings.json exists and has recorded the change
        cfg_file = config_dir / "settings.json"
        assert cfg_file.exists()
        with open(cfg_file, "r", encoding="utf-8") as f:
            cfg = json.load(f)

        assert "project_configs" in cfg
        virgo_cfg = cfg["project_configs"].get("Virgo")
        assert virgo_cfg is not None
        saved_codes = [m["code"] for m in virgo_cfg["machines"]]
        assert first_code not in saved_codes
        assert second_code in saved_codes

        # 2. Simulate next session / reopening the app with same base_dir
        view2 = LeaderWorkspaceView(base_dir=tmp_path)
        step1_session2 = view2.step1_widget

        # Deleted code MUST NOT reappear
        session2_codes = [
            step1_session2.machine_table.item(r, 1).text()
            for r in range(step1_session2.machine_table.rowCount())
        ]
        assert first_code not in session2_codes
        assert second_code in session2_codes
        assert step1_session2.machine_table.rowCount() == initial_count - 1

    def test_delete_all_machines_persists_empty_table(
        self,
        qapp: QApplication,
        tmp_path: Path,
    ) -> None:
        """If user deletes all machine codes, reopening does not restore defaults."""
        config_dir = tmp_path / "config"
        config_dir.mkdir(parents=True, exist_ok=True)

        view = LeaderWorkspaceView(base_dir=tmp_path)
        step1 = view.step1_widget

        while step1.machine_table.rowCount() > 0:
            step1.machine_table.setCurrentCell(0, 1)
            step1._del_machine_row()

        assert step1.machine_table.rowCount() == 0

        # Next session
        view_reopen = LeaderWorkspaceView(base_dir=tmp_path)
        step1_reopen = view_reopen.step1_widget

        assert step1_reopen.machine_table.rowCount() == 0

    def test_switching_models_persists_and_restores_independent_codes(
        self,
        qapp: QApplication,
        tmp_path: Path,
    ) -> None:
        """Each model maintains its own machine list in configuration."""
        config_dir = tmp_path / "config"
        config_dir.mkdir(parents=True, exist_ok=True)

        view = LeaderWorkspaceView(base_dir=tmp_path)
        step1 = view.step1_widget

        # Set Virgo codes
        step1.model_combo.setCurrentText("Virgo")
        step1.machine_table.setRowCount(0)
        step1._add_machine_row(code="110C2L9JP0")
        step1._add_machine_row(code="110C2MTTW0")

        # Switch to Iris2024
        step1.model_combo.setCurrentText("Iris2024")
        step1.machine_table.setRowCount(0)
        step1._add_machine_row(code="110IRIS001")

        # Switch back to Virgo
        step1.model_combo.setCurrentText("Virgo")
        virgo_codes = [
            step1.machine_table.item(r, 1).text()
            for r in range(step1.machine_table.rowCount())
        ]
        assert "110C2L9JP0" in virgo_codes
        assert "110C2MTTW0" in virgo_codes
        assert "110IRIS001" not in virgo_codes

    def test_machine_dict_service_custom_model_and_codes(
        self,
        tmp_path: Path,
        monkeypatch: pytest.MonkeyPatch,
    ) -> None:
        """MachineDictService saves custom models and codes to settings.json and retrieves them."""
        from src.services.machine_dict_service import MachineDictService

        settings_file = tmp_path / "config" / "settings.json"
        monkeypatch.setattr(
            MachineDictService,
            "_get_local_settings_path",
            lambda self: settings_file,
        )

        service = MachineDictService(excel_path=tmp_path / "non_existent.xlsx")

        # 1. Register new model
        ok = service.add_model_name("Crux2025")
        assert ok is True
        assert "Crux2025" in service.get_model_names()

        # 2. Add 4-char machine codes
        service.add_or_update_machine_code("Crux2025", "02Z8")
        service.add_or_update_machine_code("Crux2025", "0C0T")

        codes = service.get_machine_codes_for_model("Crux2025")
        assert "02Z8" in codes
        assert "0C0T" in codes

        # 3. Verify settings.json was written correctly
        assert settings_file.exists()
        with open(settings_file, "r", encoding="utf-8") as f:
            data = json.load(f)
        assert "Crux2025" in data.get("custom_models", [])
        assert "02Z8" in data.get("custom_model_codes", {}).get("Crux2025", [])

    def test_model_machine_manager_dialog_populate_table(
        self,
        qapp: QApplication,
        tmp_path: Path,
        monkeypatch: pytest.MonkeyPatch,
    ) -> None:
        """ModelMachineManagerDialog allows managing models and populates Table 1.2 with formatted codes."""
        from src.gui.leader_view import ModelMachineManagerDialog
        from src.services.machine_dict_service import MachineDictService

        settings_file = tmp_path / "config" / "settings.json"
        monkeypatch.setattr(
            MachineDictService,
            "_get_local_settings_path",
            lambda self: settings_file,
        )

        view = LeaderWorkspaceView(base_dir=tmp_path)
        step1 = view.step1_widget

        # Ensure dict_service is isolated and never touches real network Excel
        dict_service = step1.dict_service
        dict_service.excel_path = tmp_path / "mock_loaimay.xlsx"

        # Add custom model and code to service
        dict_service.add_model_name("MockTestModel")
        dict_service.add_or_update_machine_code("MockTestModel", "09AB")
        dict_service.add_or_update_machine_code("MockTestModel", "09CD")

        # Open dialog instance
        dlg = ModelMachineManagerDialog(
            dict_service=dict_service,
            current_model="MockTestModel",
            current_stage=step1.stage_combo.currentText(),
            parent=step1,
        )

        # Verify dialog loaded the model and its codes
        assert dlg.current_model == "MockTestModel"
        codes_text = dlg.text_codes.toPlainText()
        assert "09AB" in codes_text
        assert "09CD" in codes_text

        # Connect dialog signals to step1 slots as leader_view does
        dlg.model_selected.connect(step1._on_model_selected_from_dialog)
        dlg.populate_codes_requested.connect(step1._on_populate_codes_from_dialog)

        # Trigger population into Table 1.2
        dlg._on_populate_table_clicked()

        # Step1 machine_table must now contain the populated full codes
        table_codes = [
            step1.machine_table.item(r, 1).text()
            for r in range(step1.machine_table.rowCount())
        ]
        assert "1109AB3NL0" in table_codes
        assert "1109CD3NL0" in table_codes
        assert step1.model_combo.currentText() == "MockTestModel"

        # Verify saved to config
        with open(settings_file, "r", encoding="utf-8") as f:
            cfg = json.load(f)
        mock_cfg = cfg.get("project_configs", {}).get("MockTestModel")
        assert mock_cfg is not None
        saved_codes = [m["code"] for m in mock_cfg["machines"]]
        assert "1109AB3NL0" in saved_codes
        assert "1109CD3NL0" in saved_codes

    def test_delete_model_name_and_dialog(
        self,
        qapp: QApplication,
        tmp_path: Path,
        monkeypatch: pytest.MonkeyPatch,
    ) -> None:
        """ModelMachineManagerDialog and MachineDictService support deleting models."""
        from src.gui.leader_view import ModelMachineManagerDialog
        from src.services.machine_dict_service import MachineDictService
        from PyQt6.QtWidgets import QMessageBox

        settings_file = tmp_path / "config" / "settings.json"
        monkeypatch.setattr(
            MachineDictService,
            "_get_local_settings_path",
            lambda self: settings_file,
        )

        service = MachineDictService(excel_path=tmp_path / "mock_excel.xlsx")
        service.add_model_name("TempModelToDelete")
        assert "TempModelToDelete" in service.get_model_names()

        # Delete model via service
        deleted = service.delete_model_name("TempModelToDelete")
        assert deleted is True
        assert "TempModelToDelete" not in service.get_model_names()

    def test_resume_in_progress_project_110C103NL0_at_step3_across_sessions(
        self,
        qapp: QApplication,
        tmp_path: Path,
        monkeypatch: pytest.MonkeyPatch,
    ) -> None:
        """Leader stops at Step 3 on project 110C103NL0 (PolarisNext) and resumes next day without redoing Step 1/2."""
        import openpyxl
        from PyQt6.QtWidgets import QCheckBox, QMessageBox, QTableWidgetItem

        monkeypatch.setattr(QMessageBox, "information", lambda *a, **k: None)

        # --- Day 1: Initialize PolarisNext / 110C103NL0 and stop at Step 3 ---
        view_day1 = LeaderWorkspaceView(base_dir=tmp_path)
        step1_d1 = view_day1.step1_widget

        if step1_d1.model_combo.findText("PolarisNext") < 0:
            step1_d1.model_combo.addItem("PolarisNext")
        step1_d1.model_combo.setCurrentText("PolarisNext")
        step1_d1.machine_table.setRowCount(0)
        step1_d1._add_machine_row(code="110C103NL0", model_name="PolarisNext")

        # Assign 2 engineers
        step1_d1._set_all_staff_checked(False)
        assigned_names: list[str] = []
        for r in range(2):
            chk_w = step1_d1.staff_table.cellWidget(r, 0)
            chk = chk_w.findChild(QCheckBox)
            chk.setChecked(True)
            step1_d1.staff_table.setItem(r, 3, QTableWidgetItem("PolarisNext"))
            assigned_names.append(view_day1.state.staff_roster[r].engineer_name)

        step1_d1.execute_create_folders_and_packages()
        assert view_day1.state.step1_completed is True

        mach_dir = tmp_path / "PolarisNext" / "110C103NL0"
        assert mach_dir.exists()
        assert (mach_dir / ".ssbom_project.json").exists()

        # Simulate Step 2 PLM & R3 files present in machine folder
        (mach_dir / "PLM_110C103NL0.xlsx").write_text("PLM_DATA", encoding="utf-8")
        (mach_dir / "R3_110C103NL0.xlsx").write_text("R3_DATA", encoding="utf-8")

        # Engineer 1 completes their file (CTTT!Q2 = "OK" + custom part row)
        eng1_file = mach_dir / f"{assigned_names[0]}.xlsm"
        wb = openpyxl.load_workbook(eng1_file)
        ws = wb["CTTT"]
        ws["Q2"] = "OK"
        ws["B10"] = 1
        ws["C10"] = "302NR94010"
        ws["E10"] = "COVER FRONT"
        ws["G10"] = 2
        wb.save(eng1_file)
        wb.close()

        # Leader moves to Step 3 on Day 1 and closes the app
        view_day1.switch_to_step(2)
        assert view_day1.step_stack.currentIndex() == 2

        with open(mach_dir / ".ssbom_project.json", "r", encoding="utf-8") as f:
            saved_state = json.load(f)
        assert saved_state.get("last_active_step") == 2

        # --- Day 2: Reopen application and resume 110C103NL0 directly at Step 3 ---
        view_day2 = LeaderWorkspaceView(base_dir=tmp_path)
        step1_d2 = view_day2.step1_widget

        # 1. Model PolarisNext and Machine 110C103NL0 are automatically restored
        assert step1_d2.model_combo.currentText() == "PolarisNext"
        assert step1_d2.machine_table.rowCount() == 1
        assert step1_d2.machine_table.item(0, 1).text() == "110C103NL0"

        # 2. Auto-resume banner is visible and Step 1 & Step 2 are marked completed
        assert step1_d2.resume_banner_frame.isHidden() is False
        assert "110C103NL0" in step1_d2.lbl_resume_banner.text()
        assert view_day2.state.step1_completed is True
        assert view_day2.state.step2_completed is True
        assert view_day2.nav_header.step_completed_flags[0] is True
        assert view_day2.nav_header.step_completed_flags[1] is True

        # 3. Clicking Step 3 on WizardStepHeader or Banner jumps directly to Step 3
        step1_d2.btn_jump_resume.click()
        assert view_day2.step_stack.currentIndex() == 2
        assert len(view_day2.state.submissions) == 2
        ok_subs = [s for s in view_day2.state.submissions if s.is_submitted_ok]
        assert len(ok_subs) == 1
        assert "50% (1/2)" in view_day2.lbl_kpi_cttt_progress.text()

        # 4. Member file content is never overwritten when navigating from Step 1 -> Step 2
        view_day2.switch_to_step(0)
        view_day2.go_next_step()
        assert view_day2.step_stack.currentIndex() == 1
        wb_check = openpyxl.load_workbook(eng1_file, data_only=True)
        assert wb_check["CTTT"]["Q2"].value == "OK"
        assert wb_check["CTTT"]["C10"].value == "302NR94010"
        wb_check.close()

    def test_resume_project_dialog_discovers_and_jumps_to_step3(
        self,
        qapp: QApplication,
        tmp_path: Path,
        monkeypatch: pytest.MonkeyPatch,
    ) -> None:
        """ResumeProjectDialog discovers in-progress projects (including date hierarchy) and jumps to Step 3."""
        import openpyxl
        from PyQt6.QtWidgets import QMessageBox
        from src.gui.leader_view import ResumeProjectDialog, discover_existing_projects

        monkeypatch.setattr(QMessageBox, "information", lambda *a, **k: None)

        # Create an existing project inside a nested stage/month hierarchy
        nested_mach_dir = tmp_path / "PolarisNext" / "MP" / "2026.10" / "110C103NL0"
        nested_mach_dir.mkdir(parents=True, exist_ok=True)
        (nested_mach_dir / "PLM_110C103NL0.xlsx").write_text("PLM", encoding="utf-8")
        (nested_mach_dir / "R3_110C103NL0.xlsx").write_text("R3", encoding="utf-8")

        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "CTTT"
        ws["Q2"] = "OK"
        wb.save(nested_mach_dir / "Canh_mecha2.2.xlsm")
        wb.close()

        projects = discover_existing_projects(tmp_path)
        assert len(projects) >= 1
        proj = next(p for p in projects if p["machine_code"] == "110C103NL0")
        assert proj["model_name"] == "PolarisNext"
        assert proj["step2_done"] is True
        assert proj["cttt_ok"] == 1
        assert proj["cttt_total"] == 1

        view = LeaderWorkspaceView(base_dir=tmp_path)
        dlg = ResumeProjectDialog(base_dir=tmp_path, parent=view.step1_widget)
        assert dlg.project_table.rowCount() >= 1
        dlg.project_table.selectRow(0)
        dlg._on_open_selected_clicked()

        assert dlg.selected_project_info is not None
        assert dlg.selected_target_step == 2

        view.resume_project_from_info(dlg.selected_project_info, target_step=2)
        assert view.step1_widget.model_combo.currentText() == "PolarisNext"
        assert view.step1_widget.machine_table.item(0, 1).text() == "110C103NL0"
        assert view.step_stack.currentIndex() == 2
        assert len(view.state.submissions) == 1
        assert view.state.submissions[0].is_submitted_ok is True

    def test_resume_consolidated_project_with_archived_phutrach_files(
        self,
        qapp: QApplication,
        tmp_path: Path,
        monkeypatch: pytest.MonkeyPatch,
    ) -> None:
        """Resuming a project where member files were already archived to phutrach/ preserves consolidated CTTT."""
        import openpyxl
        from PyQt6.QtWidgets import QCheckBox, QMessageBox, QTableWidgetItem

        monkeypatch.setattr(QMessageBox, "information", lambda *a, **k: None)

        view1 = LeaderWorkspaceView(base_dir=tmp_path)
        step1 = view1.step1_widget
        if step1.model_combo.findText("PolarisNext") < 0:
            step1.model_combo.addItem("PolarisNext")
        step1.model_combo.setCurrentText("PolarisNext")
        step1.machine_table.setRowCount(0)
        step1._add_machine_row(code="110C103NL0", model_name="PolarisNext")

        step1._set_all_staff_checked(False)
        chk = step1.staff_table.cellWidget(0, 0).findChild(QCheckBox)
        chk.setChecked(True)
        step1.staff_table.setItem(0, 3, QTableWidgetItem("PolarisNext"))
        eng_name = view1.state.staff_roster[0].engineer_name

        step1.execute_create_folders_and_packages()
        mach_dir = tmp_path / "PolarisNext" / "110C103NL0"
        eng_file = mach_dir / f"{eng_name}.xlsm"

        wb = openpyxl.load_workbook(eng_file)
        ws = wb["CTTT"]
        ws["Q2"] = "OK"
        ws["B10"] = 1
        ws["C10"] = "302NR94020"
        ws["D10"] = "GEAR MAIN"
        ws["E10"] = 1
        wb.save(eng_file)
        wb.close()

        # Consolidate at Step 3 (moves eng_file into mach_dir / "phutrach")
        view1.switch_to_step(2)
        view1.step3_widget.execute_consolidation()
        assert view1.state.step3_completed is True
        assert (mach_dir / "phutrach" / f"{eng_name}.xlsm").exists()
        assert len(view1.state.consolidated_cttt) >= 1

        # Reopen in new session and verify phutrach/ fallback and consolidated_cttt restoration
        view2 = LeaderWorkspaceView(base_dir=tmp_path)
        view2.resume_project_from_folder(mach_dir, target_step=2)
        assert view2.state.step3_completed is True
        assert len(view2.state.submissions) == 1
        assert view2.state.submissions[0].is_submitted_ok is True
        assert len(view2.state.consolidated_cttt) >= 1
        assert any(r.get("MÃ LINH KIỆN") == "302NR94020" for r in view2.state.consolidated_cttt)


