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

        # Consolidate at Step 3 (with archive_files=True to test archived phutrach/ resume)
        view1.switch_to_step(2)
        view1.step3_widget.execute_consolidation(archive_files=True)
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

    def test_project_manager_filters_junk_and_supports_delete(
        self, qapp, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        """discover_existing_projects hides junk/backup/sample_data by default and supports deletion."""
        from src.gui.leader_view import (
            ResumeProjectDialog,
            delete_project_from_disk_and_settings,
            discover_existing_projects,
            save_machine_project_state,
        )

        # 1. Valid project
        valid_dir = tmp_path / "VIRGO2" / "T10C4B2US0"
        valid_dir.mkdir(parents=True)
        save_machine_project_state(
            valid_dir,
            {"machine_code": "T10C4B2US0", "model_name": "VIRGO2", "stage": "DMT"},
        )

        # 2. Junk / backup / repo folders
        backup_dir = tmp_path / "VIRGO2" / "BACKUP_BEFORE_VIRGO2_FILTER"
        backup_dir.mkdir(parents=True)
        (backup_dir / "PLM_T10C4B2US0.xlsx").write_bytes(b"dummy")

        sample_dir = tmp_path / "sample_data" / "RUN"
        sample_dir.mkdir(parents=True)
        save_machine_project_state(
            sample_dir,
            {"machine_code": "RUN", "model_name": "sample_data", "stage": "MP"},
        )

        scratch_dir = tmp_path / "scratch" / "REPRO_USER"
        scratch_dir.mkdir(parents=True)
        (scratch_dir / "PLM_REPRO.xlsx").write_bytes(b"dummy")

        # Default scan excludes junk/repo dirs
        clean_list = discover_existing_projects(tmp_path, include_junk=False)
        codes_clean = [p["machine_code"] for p in clean_list]
        assert "T10C4B2US0" in codes_clean
        assert "BACKUP_BEFORE_VIRGO2_FILTER" not in codes_clean
        assert "RUN" not in codes_clean
        assert "REPRO_USER" not in codes_clean

        # Scan with include_junk=True includes backup folder (while still skipping repo system dirs)
        all_list = discover_existing_projects(tmp_path, include_junk=True)
        codes_all = [p["machine_code"] for p in all_list]
        assert "T10C4B2US0" in codes_all
        assert "BACKUP_BEFORE_VIRGO2_FILTER" in codes_all

        # Dialog UI has management buttons, search box, and hide-junk checkbox
        dlg = ResumeProjectDialog(base_dir=tmp_path)
        assert hasattr(dlg, "btn_add_project")
        assert hasattr(dlg, "btn_open_dir")
        assert hasattr(dlg, "btn_delete_project")
        assert hasattr(dlg, "btn_cleanup_junk")
        assert hasattr(dlg, "edit_search")
        assert hasattr(dlg, "chk_hide_junk")
        assert dlg.chk_hide_junk.isChecked() is True
        assert dlg.project_table.rowCount() == 1

        # Unchecking hide_junk reveals BACKUP_BEFORE_VIRGO2_FILTER
        dlg.chk_hide_junk.setChecked(False)
        assert dlg.project_table.rowCount() == 2

        # Search box filters rows live
        dlg.edit_search.setText("BACKUP")
        assert dlg.project_table.rowCount() == 1
        dlg.edit_search.setText("")

        # Delete backup folder via helper
        ok = delete_project_from_disk_and_settings(
            backup_dir,
            machine_code="BACKUP_BEFORE_VIRGO2_FILTER",
            model_name="VIRGO2",
        )
        assert ok is True
        assert not backup_dir.exists()

    def test_multi_machine_project_container_detection_and_resume(
        self, qapp, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        """Verifies multi-machine project container (e.g. LEO/DMT_BOM) is inspected, discovered, and resumed with all machines."""
        from PyQt6.QtWidgets import QMessageBox
        from src.gui.leader_view import (
            LeaderWorkspaceView,
            detect_machine_subdirectories,
            discover_existing_projects,
            inspect_project_path,
            save_machine_project_state,
        )

        monkeypatch.setattr(QMessageBox, "information", lambda *a, **k: None)

        # 1. Setup multi-machine folder structure: LEO/DMT_BOM/ with 3 machine subfolders
        proj_root = tmp_path / "LEO" / "DMT_BOM"
        m1_dir = proj_root / "T10C172US1"
        m2_dir = proj_root / "T10C2D2US1"
        m3_dir = proj_root / "T10C2F9JP1"
        for d, code in [(m1_dir, "T10C172US1"), (m2_dir, "T10C2D2US1"), (m3_dir, "T10C2F9JP1")]:
            d.mkdir(parents=True)
            save_machine_project_state(
                d,
                {"machine_code": code, "model_name": "LEO", "stage": "DMT", "step1_completed": True},
            )
            (d / "Son_mecha1.xlsm").write_bytes(b"dummy")

        # System subfolder that should NOT be detected as a machine
        (proj_root / "PLM").mkdir()
        (proj_root / "PLM" / "test.xlsx").write_bytes(b"dummy")

        # 2. Test detect_machine_subdirectories
        sub_dirs = detect_machine_subdirectories(proj_root)
        sub_names = [d.name for d in sub_dirs]
        assert len(sub_dirs) == 3
        assert "T10C172US1" in sub_names
        assert "T10C2D2US1" in sub_names
        assert "T10C2F9JP1" in sub_names
        assert "PLM" not in sub_names

        # 3. Test inspect_project_path on container
        info = inspect_project_path(proj_root)
        assert info.get("is_container") is True
        assert info.get("model_name") == "LEO"
        assert info.get("stage") == "DMT"
        assert len(info.get("machines", [])) == 3

        # 4. Test discover_existing_projects finds all 3 machines
        discovered = discover_existing_projects(tmp_path, include_junk=False)
        disc_codes = [p["machine_code"] for p in discovered]
        assert "T10C172US1" in disc_codes
        assert "T10C2D2US1" in disc_codes
        assert "T10C2F9JP1" in disc_codes
        assert "DMT_BOM" not in disc_codes  # Container itself must NOT be treated as a single machine

        # 5. Test resume_project_from_folder populates ALL 3 machines and updates base_dir
        view = LeaderWorkspaceView(base_dir=tmp_path / "old_nonexistent_base")
        view.resume_project_from_folder(proj_root, target_step=1)

        # Verify Table 1.2 has all 3 machines
        assert view.step1_widget.machine_table.rowCount() == 3
        table_codes = [
            view.step1_widget.machine_table.item(r, 1).text()
            for r in range(view.step1_widget.machine_table.rowCount())
        ]
        assert sorted(table_codes) == ["T10C172US1", "T10C2D2US1", "T10C2F9JP1"]

        # Verify Model and Stage were restored
        assert view.step1_widget.model_combo.currentText() == "LEO"
        assert "DMT" in view.step1_widget.stage_combo.currentText()

        # Verify base_dir preserves the resumed container path (LEO/DMT_BOM) matching pasted path convention (P1.4)
        assert Path(view.step1_widget.edit_base_dir.text()).resolve() == proj_root.resolve()

        # Verify Step 2 sourcing table has all 3 machines
        assert view.step2_widget.sourcing_table.rowCount() == 3

    def test_unified_leo_project_manages_prt_and_mfp_variants_together(
        self, qapp, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        """Leo PRT and Leo MFP machines are managed under a single unified Leo project folder while distributing packages to their respective engineers."""
        from PyQt6.QtWidgets import QCheckBox, QComboBox, QMessageBox, QTableWidgetItem
        from src.gui.leader_view import LeaderWorkspaceView

        monkeypatch.setattr(QMessageBox, "information", lambda *a, **k: None)

        view = LeaderWorkspaceView(base_dir=tmp_path)
        step1 = view.step1_widget

        # Clear table and add 1 Leo PRT machine (T10C183NL1) and 1 Leo MFP machine (T10C172US1)
        step1.machine_table.setRowCount(0)
        step1._add_machine_row(code="T10C183NL1")
        step1._add_machine_row(code="T10C172US1")
        step1._sync_models_and_staff_from_machine_table(sync_model_combo=True)

        assert step1.machine_table.item(0, 2).text() == "LeoPRT"
        assert step1.machine_table.item(1, 2).text() == "LeoMFP"
        assert step1.model_combo.currentText() in ("Leo", "LEO")

        # Assign Engineer 0 to Leo PRT and Engineer 1 to Leo MFP
        step1._set_all_staff_checked(False)
        eng_prt = view.state.staff_roster[0].engineer_name
        eng_mfp = view.state.staff_roster[1].engineer_name

        chk0 = step1.staff_table.cellWidget(0, 0).findChild(QCheckBox)
        chk0.setChecked(True)
        combo0 = step1.staff_table.cellWidget(0, 3)
        if isinstance(combo0, QComboBox):
            combo0.setEditText("Leo PRT")
        step1.staff_table.setItem(0, 3, QTableWidgetItem("Leo PRT"))
        view.state.staff_roster[0].machine_code = "Leo PRT"
        view.state.staff_roster[0].allowed_models = "Leo PRT"

        chk1 = step1.staff_table.cellWidget(1, 0).findChild(QCheckBox)
        chk1.setChecked(True)
        combo1 = step1.staff_table.cellWidget(1, 3)
        if isinstance(combo1, QComboBox):
            combo1.setEditText("Leo MFP")
        step1.staff_table.setItem(1, 3, QTableWidgetItem("Leo MFP"))
        view.state.staff_roster[1].machine_code = "Leo MFP"
        view.state.staff_roster[1].allowed_models = "Leo MFP"

        # Test Step 1 model filter in Table 1.3
        assert hasattr(step1, "combo_staff_model_filter")
        step1.combo_staff_model_filter.setCurrentText("LeoPRT")
        step1._filter_staff_table()
        assert not step1.staff_table.isRowHidden(0)
        assert step1.staff_table.isRowHidden(1)

        step1.combo_staff_model_filter.setCurrentIndex(0)
        step1._filter_staff_table()
        assert not step1.staff_table.isRowHidden(0)
        assert not step1.staff_table.isRowHidden(1)

        # Execute folder & package creation
        step1.execute_create_folders_and_packages()

        # Both machines MUST be inside the unified Leo folder, NOT split into LeoPRT/ and LeoMFP/
        unified_dir = tmp_path / step1.model_combo.currentText()
        prt_dir = unified_dir / "T10C183NL1"
        mfp_dir = unified_dir / "T10C172US1"
        assert prt_dir.is_dir()
        assert mfp_dir.is_dir()
        assert not (tmp_path / "LeoPRT").exists()
        assert not (tmp_path / "LeoMFP").exists()

        # Verify engineer package distribution per variant
        assert (prt_dir / f"{eng_prt}.xlsm").exists()
        assert not (prt_dir / f"{eng_mfp}.xlsm").exists()
        assert (mfp_dir / f"{eng_mfp}.xlsm").exists()
        assert not (mfp_dir / f"{eng_prt}.xlsm").exists()





