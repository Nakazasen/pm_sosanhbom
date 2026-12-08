"""Unit tests for MemberRosterDialog GUI component."""

from __future__ import annotations

from pathlib import Path
from unittest.mock import patch
import pytest
from PyQt6.QtWidgets import QApplication

from src.gui.member_roster_dialog import MemberRosterDialog
from src.core.member_database import MemberRecord


class TestMemberRosterDialog:
    """Test suite for MemberRosterDialog."""

    def test_dialog_loads_roster_and_filters(self, qapp: QApplication, tmp_path: Path) -> None:
        """Verify dialog populates table and filters correctly."""
        local_dir = tmp_path / "app"
        remote_file = tmp_path / "remote" / "ssbom_master.db"

        dlg = MemberRosterDialog(base_dir=local_dir, remote_db_path=remote_file)

        # Initially loaded 38 canonical engineers
        assert dlg.member_table.rowCount() == 38

        # Filter by department "Cơ 1"
        dlg.combo_dept_filter.setCurrentText("Cơ 1")
        assert dlg.member_table.rowCount() == 12

        # Search filter
        dlg.search_edit.setText("Son_mecha1")
        assert dlg.member_table.rowCount() == 1

        # Clear search
        dlg.search_edit.clear()
        dlg.combo_dept_filter.setCurrentText("Tất cả")
        assert dlg.member_table.rowCount() == 38

    def test_dialog_add_and_delete_member_flow(self, qapp: QApplication, tmp_path: Path) -> None:
        """Verify adding and deleting a member via dialog methods."""
        local_dir = tmp_path / "app"
        remote_file = tmp_path / "remote" / "ssbom_master.db"

        dlg = MemberRosterDialog(base_dir=local_dir, remote_db_path=remote_file)

        # Set form data
        dlg.txt_account_id.setText("Test_NewMember")
        dlg.txt_full_name.setText("Kỹ sư Kiểm thử")
        dlg.combo_dept.setCurrentText("Cơ 1")
        dlg.combo_sub_unit.setCurrentText("DRUM")

        # Mock QMessageBox to prevent popups during test
        with patch("src.gui.member_roster_dialog.QMessageBox.information"):
            dlg._on_add_member()

        assert dlg.member_table.rowCount() == 39

        # Find and select the row containing Test_NewMember
        target_row = -1
        for r in range(dlg.member_table.rowCount()):
            if dlg.member_table.item(r, 1).text() == "Test_NewMember":
                target_row = r
                break
        assert target_row >= 0
        dlg.member_table.selectRow(target_row)
        assert dlg.txt_account_id.text() == "Test_NewMember"
        assert dlg.txt_full_name.text() == "Kỹ sư Kiểm thử"

        # Delete the member
        with patch("src.gui.member_roster_dialog.QMessageBox.question", return_value=16384):  # StandardButton.Yes
            with patch("src.gui.member_roster_dialog.QMessageBox.information"):
                dlg._on_delete_member()

        assert dlg.member_table.rowCount() == 38

    def test_dialog_edit_account_id_and_multi_subunits(self, qapp: QApplication, tmp_path: Path) -> None:
        """Verify that account_id can be edited (unlocked) and multi-subunits can be saved."""
        local_dir = tmp_path / "app"
        remote_file = tmp_path / "remote" / "ssbom_master.db"

        dlg = MemberRosterDialog(base_dir=local_dir, remote_db_path=remote_file)

        # Select row for Son_mecha1
        target_row = -1
        for r in range(dlg.member_table.rowCount()):
            if dlg.member_table.item(r, 1).text() == "Son_mecha1":
                target_row = r
                break
        assert target_row >= 0
        dlg.member_table.selectRow(target_row)
        assert dlg.txt_account_id.isReadOnly() is False
        assert dlg.txt_account_id.text() == "Son_mecha1"

        # Edit account_id and multi-subunits
        dlg.txt_account_id.setText("Son_mecha1_edited")
        dlg.txt_full_name.setText("Nguyễn Văn Sơn Cải Tiến")
        dlg.combo_sub_unit.setEditText("LSU, DRUM")

        with patch("src.gui.member_roster_dialog.QMessageBox.information"):
            dlg._on_update_member()

        # Check that table updated with new account_id and multi-subunits
        found = False
        for r in range(dlg.member_table.rowCount()):
            if dlg.member_table.item(r, 1).text() == "Son_mecha1_edited":
                assert dlg.member_table.item(r, 2).text() == "Nguyễn Văn Sơn Cải Tiến"
                assert dlg.member_table.item(r, 4).text() == "LSU, DRUM"
                found = True
                break
        assert found is True

    def test_dialog_machine_names_and_picker(self, qapp: QApplication, tmp_path: Path) -> None:
        """Verify machine_names column, multi-model assignment, and search filtering."""
        from src.gui.member_roster_dialog import SelectMachinesDialog

        local_dir = tmp_path / "app"
        remote_file = tmp_path / "remote" / "ssbom_master.db"

        dlg = MemberRosterDialog(base_dir=local_dir, remote_db_path=remote_file)

        # Verify 8 columns with "Dòng máy" at column 5
        assert dlg.member_table.columnCount() == 8
        assert dlg.member_table.horizontalHeaderItem(5).text() == "Dòng máy"

        # Select first member
        dlg.member_table.selectRow(0)
        acc_id = dlg.txt_account_id.text()
        assert bool(acc_id) is True

        # Assign multiple machine models
        dlg.txt_machine_names.setText("Virgo, 6th Next")
        with patch("src.gui.member_roster_dialog.QMessageBox.information"):
            dlg._on_update_member()

        # Check that table updated column 5 with normalized name
        assert dlg.member_table.item(0, 5).text() == "Virgo, 6th Next"

        # Test searching by machine model name
        dlg.search_edit.setText("6th Next")
        assert dlg.member_table.rowCount() == 1
        assert dlg.member_table.item(0, 1).text() == acc_id

        # Test SelectMachinesDialog
        selector = SelectMachinesDialog(["Virgo", "Iris 2024", "6th Next"], ["virgo"])
        assert "Virgo" in selector.get_selected()
        assert len(selector.get_selected()) == 1

        selector._select_all()
        assert len(selector.get_selected()) == 3
        assert "Iris2024" in selector.get_selected()
        assert "6thNext" in selector.get_selected()

        selector._deselect_all()
        assert len(selector.get_selected()) == 0

    def test_dialog_model_filter(self, qapp: QApplication, tmp_path: Path) -> None:
        """Verify filtering members by machine model dropdown (Requirement 2)."""
        local_dir = tmp_path / "app"
        remote_file = tmp_path / "remote" / "ssbom_master.db"

        dlg = MemberRosterDialog(base_dir=local_dir, remote_db_path=remote_file)

        # Assign "Leo PRT" to member 0, "Leo MFP" to member 1, and "Virgo" to member 2
        dlg.member_table.selectRow(0)
        dlg.txt_machine_names.setText("Leo PRT")
        with patch("src.gui.member_roster_dialog.QMessageBox.information"):
            dlg._on_update_member()

        dlg.member_table.selectRow(1)
        dlg.txt_machine_names.setText("Leo MFP")
        with patch("src.gui.member_roster_dialog.QMessageBox.information"):
            dlg._on_update_member()

        dlg.member_table.selectRow(2)
        dlg.txt_machine_names.setText("Virgo")
        with patch("src.gui.member_roster_dialog.QMessageBox.information"):
            dlg._on_update_member()

        # Reload filter combo
        dlg._reload_models_filter()
        assert dlg.combo_model_filter.findText("Leo PRT") >= 0
        assert dlg.combo_model_filter.findText("Leo MFP") >= 0

        # Filter by "Leo PRT"
        dlg.combo_model_filter.setCurrentText("Leo PRT")
        matching_rows = dlg.member_table.rowCount()
        # Should match member 0 (and any members with "(Tất cả)")
        acc_ids = [dlg.member_table.item(r, 1).text() for r in range(matching_rows)]
        assert dlg.member_table.item(0, 1).text() in acc_ids

        # Filter by "Leo" (family prefix) -> Matches both Leo PRT and Leo MFP!
        dlg.combo_model_filter.addItem("Leo")
        dlg.combo_model_filter.setCurrentText("Leo")
        acc_ids_leo = [dlg.member_table.item(r, 1).text() for r in range(dlg.member_table.rowCount())]
        assert "Son_mecha1" in acc_ids_leo

    def test_dialog_in_table_editing_and_batch_save(self, qapp: QApplication, tmp_path: Path) -> None:
        """Verify in-table direct cell editing and 1-click batch save (Requirement 3)."""
        local_dir = tmp_path / "app"
        remote_file = tmp_path / "remote" / "ssbom_master.db"

        dlg = MemberRosterDialog(base_dir=local_dir, remote_db_path=remote_file)

        # Directly edit department of row 0 and notes of row 1 in the table
        acc_id_0 = dlg.member_table.item(0, 1).text()
        acc_id_1 = dlg.member_table.item(1, 1).text()

        item_dept_0 = dlg.member_table.item(0, 3)
        assert item_dept_0 is not None
        item_dept_0.setText("Cơ 3")  # Triggers _on_table_item_changed

        item_notes_1 = dlg.member_table.item(1, 7)
        assert item_notes_1 is not None
        item_notes_1.setText("Ghi chú sửa trực tiếp")

        # Dirty tracking should have 2 records
        assert len(dlg._dirty_records) == 2
        assert dlg.btn_save_all.isEnabled() is True
        assert "2" in dlg.btn_save_all.text()

        # Save all dirty records in 1 click
        with patch("src.gui.member_roster_dialog.QMessageBox.information"):
            dlg._on_save_all_clicked()

        assert len(dlg._dirty_records) == 0
        assert dlg.btn_save_all.isEnabled() is False

        # Verify persisted in SQLite
        members = dlg.db_manager.get_members()
        m0 = next((m for m in members if m.account_id == acc_id_0), None)
        assert m0 is not None
        assert m0.department == "Cơ 3"
        m1 = next((m for m in members if m.account_id == acc_id_1), None)
        assert m1 is not None
        assert m1.notes == "Ghi chú sửa trực tiếp"

    def test_dialog_batch_edit_multiple_members(self, qapp: QApplication, tmp_path: Path) -> None:
        """Verify multi-row selection batch edit panel (Requirement 3)."""
        from PyQt6.QtCore import QItemSelectionModel

        local_dir = tmp_path / "app"
        remote_file = tmp_path / "remote" / "ssbom_master.db"

        dlg = MemberRosterDialog(base_dir=local_dir, remote_db_path=remote_file)

        # Select row 0, 1, 2 using multi-row selection
        dlg.member_table.clearSelection()
        for r in range(3):
            dlg.member_table.selectionModel().select(
                dlg.member_table.model().index(r, 0),
                QItemSelectionModel.SelectionFlag.Select | QItemSelectionModel.SelectionFlag.Rows,
            )

        # Selection changed triggers batch mode
        assert dlg.batch_form_widget.isHidden() is False
        assert dlg.single_form_widget.isHidden() is True

        # Set batch values
        dlg.combo_batch_dept.setCurrentText("Cơ 2")
        dlg.combo_batch_subunit.setCurrentText("DRUM")
        dlg.txt_batch_machines.setText("Leo PRT, Leo MFP")
        dlg.chk_batch_append_machine.setChecked(False)

        # Apply batch changes
        with patch("src.gui.member_roster_dialog.QMessageBox.information"):
            dlg._on_batch_apply_clicked()

        assert len(dlg._dirty_records) == 3
        for r in range(3):
            acc_id = dlg.member_table.item(r, 1).text()
            rec = dlg._dirty_records[acc_id]
            assert rec.department == "Cơ 2"
            assert rec.default_sub_unit == "DRUM"
            assert "Leo PRT" in rec.machine_names
            assert "Leo MFP" in rec.machine_names

        # Save all
        with patch("src.gui.member_roster_dialog.QMessageBox.information"):
            dlg._on_save_all_clicked()

        assert len(dlg._dirty_records) == 0

    def test_dialog_form_auto_staging_and_preserve_on_switch(self, qapp: QApplication, tmp_path: Path) -> None:
        """Verify that editing single form fields auto-stages in memory, updates table cells,
        preserves changes when switching rows without loss, and batch saves all at once."""
        local_dir = tmp_path / "app"
        remote_file = tmp_path / "remote" / "ssbom_master.db"

        dlg = MemberRosterDialog(base_dir=local_dir, remote_db_path=remote_file)

        # 1. Select row 0
        dlg.member_table.selectRow(0)
        acc_0 = dlg.member_table.item(0, 1).text()
        assert dlg.txt_account_id.text() == acc_0
        orig_name_0 = dlg.txt_full_name.text()

        # Edit form fields for row 0
        dlg.txt_full_name.setText(orig_name_0 + " (AutoStaged)")
        dlg.txt_machine_names.setText("Leo PRT, Leo MFP")
        dlg.txt_notes.setText("Ghi chu tu dong")

        # Verify auto-staged in _dirty_records
        assert acc_0 in dlg._dirty_records
        assert dlg._dirty_records[acc_0].full_name == orig_name_0 + " (AutoStaged)"
        assert dlg._dirty_records[acc_0].machine_names == "Leo PRT, Leo MFP"
        assert dlg.member_table.item(0, 2).text() == orig_name_0 + " (AutoStaged)"
        assert dlg.member_table.item(0, 5).text() == "Leo PRT, Leo MFP"
        assert len(dlg._dirty_records) == 1
        assert "(1)" in dlg.btn_save_all.text()

        # 2. Select row 1 WITHOUT clicking any update button
        dlg.member_table.selectRow(1)
        acc_1 = dlg.member_table.item(1, 1).text()
        assert dlg.txt_account_id.text() == acc_1

        # Check that row 0 data in _dirty_records and table is 100% PRESERVED!
        assert acc_0 in dlg._dirty_records
        assert dlg.member_table.item(0, 2).text() == orig_name_0 + " (AutoStaged)"

        # Edit row 1
        dlg.combo_dept.setCurrentText("Cơ 3")
        dlg.txt_machine_names.setText("Virgo, Iris 2024")

        # Verify row 1 also auto-staged
        assert acc_1 in dlg._dirty_records
        assert dlg._dirty_records[acc_1].department == "Cơ 3"
        assert len(dlg._dirty_records) == 2
        assert "(2)" in dlg.btn_save_all.text()

        # 3. Select row 0 again and verify form displays the staged data!
        dlg.member_table.selectRow(0)
        assert dlg.txt_full_name.text() == orig_name_0 + " (AutoStaged)"
        assert dlg.txt_machine_names.text() == "Leo PRT, Leo MFP"
        assert dlg.txt_notes.text() == "Ghi chu tu dong"

        # 4. Click Save All once to commit both to SQLite DB
        with patch("src.gui.member_roster_dialog.QMessageBox.information"):
            dlg._on_save_all_clicked()

        assert len(dlg._dirty_records) == 0
        assert "(0)" in dlg.btn_save_all.text()

        # Verify persisted in DB
        members = dlg.db_manager.get_members()
        m0 = next(m for m in members if m.account_id == acc_0)
        assert m0.full_name == orig_name_0 + " (AutoStaged)"
        assert "Leo PRT" in m0.machine_names
        m1 = next(m for m in members if m.account_id == acc_1)
        assert m1.department == "Cơ 3"
        assert "Virgo" in m1.machine_names


