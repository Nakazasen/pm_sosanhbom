"""Unit and GUI integration tests for Step 4 BOM source file Undo."""

from __future__ import annotations

import json
from pathlib import Path

import openpyxl
import pytest
from PyQt6.QtCore import Qt
from PyQt6.QtWidgets import QApplication, QMessageBox

from src.gui.bom_undo_dialog import BomSourceUndoDialog
from src.gui.leader_view import LeaderWorkspaceView
from src.reporting.form_ssbom_builder import FormSsbomTemplateBuilder
from src.services.bom_source_undo import (
    discover_undo_machine_dirs,
    execute_undo_plans,
    inspect_machine_undo_plan,
)
from src.ui.i18n import get_i18n


def _make_plm_xlsx(path: Path, part_code: str = "302K901010", qty: float = 2.0) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(
        [
            "Home",
            "Level",
            "Item Type",
            "Item ID",
            "Has Children",
            "Quantity",
            "1st Parts",
            "2nd BOM Flag",
            "Occurrence Effectivities",
            "Item Revision Projects List",
            "Item Name",
            "Notice No",
            "Item Rev",
            "Item Rev Status",
        ]
    )
    ws.append(
        ["", "1", "Part", part_code, "False", f"{qty:.3f}", "", "", "", "", "BRACKET", "", "01", "Released"]
    )
    wb.save(path)
    wb.close()


def _make_r3_xls(path: Path, part_code: str = "302K901010", qty: float = 2.0) -> None:
    lines = [
        "Dynamic List Display",
        "",
        "Multilevel BOM",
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


def _populate_archived_machine_dir(
    m_dir: Path,
    code: str,
    with_bom: bool = True,
    with_backup: bool = True,
    with_meta: bool = True,
) -> None:
    pt_dir = m_dir / "phutrach"
    old_dir = m_dir / "capnhat" / "old"
    pt_dir.mkdir(parents=True, exist_ok=True)
    old_dir.mkdir(parents=True, exist_ok=True)

    _make_member_xlsm(pt_dir / "Chinh_mecha1.1.xlsm")
    _make_member_xlsm(pt_dir / "Minh_mecha2.1.xlsm", part_code="302K902020")
    _make_plm_xlsx(old_dir / f"PLM_{code}.xlsx")
    _make_r3_xls(old_dir / f"R3_{code}_10_11_2026.xls")
    if with_bom:
        (m_dir / f"BOM_{code}.xlsm").write_bytes(b"MASTER_BOM_BYTES" * 80)
    if with_backup:
        (old_dir / f"BOM_{code}_backup_20261113_115751.xlsm").write_bytes(b"OLD_BACKUP_BYTES")
    if with_meta:
        meta = {
            "machine_code": code,
            "model_name": "LeoMFP",
            "step4_completed": with_bom,
            "bom_output_file": f"BOM_{code}.xlsm" if with_bom else "",
        }
        (m_dir / ".ssbom_project.json").write_text(json.dumps(meta), encoding="utf-8")


class TestBomSourceUndo:
    def test_discover_undo_machine_dirs_multi_branch_and_single(self, tmp_path: Path) -> None:
        container = tmp_path / "LEO" / "DMT_BOM"
        mfp_dir = container / "LeoMFP" / "DMT" / "2026.11" / "T10C2B3NL1"
        prt_dir = container / "LeoPRT" / "DMT" / "2026.11" / "T10C183NL1"
        _populate_archived_machine_dir(mfp_dir, "T10C2B3NL1")
        _populate_archived_machine_dir(prt_dir, "T10C183NL1")

        # Excluded folders that must never be picked up
        ignored_dirs = [
            container / "LeoPRT" / "backup_before_leoprt_filter" / "T10C183NL1",
            container / "Packing" / "T10C999ZZ1",
            container / "data" / "T10C888ZZ1",
            container / "3 ký tự đầu" / "T10C777ZZ1",
        ]
        for ig in ignored_dirs:
            ig.mkdir(parents=True, exist_ok=True)
            _make_plm_xlsx(ig / "PLM_IGNORED.xlsx")

        found_from_container = discover_undo_machine_dirs(container)
        assert [p.resolve() for p in found_from_container] == sorted(
            [mfp_dir.resolve(), prt_dir.resolve()],
            key=lambda p: (p.parent.as_posix().lower(), p.name.upper()),
        )

        # Direct selection of a single machine directory returns [mfp_dir]
        found_single = discover_undo_machine_dirs(mfp_dir)
        assert [p.resolve() for p in found_single] == [mfp_dir.resolve()]

    def test_manifest_archive_and_undo_option_a_modes(
        self, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        monkeypatch.setenv("SSBOM_DISABLE_EXCEL_COM", "1")
        monkeypatch.setattr(
            "src.reporting.form_ssbom_builder.is_unc_path_accessible", lambda *a, **k: False
        )

        m_dir = tmp_path / "LeoMFP" / "DMT" / "2026.11" / "T10C2B3NL1"
        m_dir.mkdir(parents=True, exist_ok=True)
        (m_dir / ".ssbom_project.json").write_text(
            json.dumps({"machine_code": "T10C2B3NL1", "model_name": "LeoMFP"}),
            encoding="utf-8",
        )
        plm_p = m_dir / "PLM_T10C2B3NL1.xlsx"
        r3_p = m_dir / "R3_T10C2B3NL1.xls"
        mf1 = m_dir / "Chinh_mecha1.1.xlsm"
        mf2 = m_dir / "Minh_mecha2.1.xlsm"
        _make_plm_xlsx(plm_p)
        _make_r3_xls(r3_p)
        _make_member_xlsm(mf1)
        _make_member_xlsm(mf2, part_code="302K902020")

        builder = FormSsbomTemplateBuilder(base_dir=tmp_path)
        bom_out = builder.build_for_machine(
            machine_code="T10C2B3NL1",
            machine_dir=m_dir,
            plm_path=plm_p,
            r3_path=r3_p,
            overwrite=True,
            archive_inputs=True,
        )
        assert bom_out.exists()

        meta_after_build = json.loads((m_dir / ".ssbom_project.json").read_text(encoding="utf-8"))
        manifest = meta_after_build.get("last_archived_files", {})
        assert manifest["plm_files"] == ["PLM_T10C2B3NL1.xlsx"]
        assert manifest["r3_files"] == ["R3_T10C2B3NL1.xls"]
        assert sorted(manifest["member_files"]) == ["Chinh_mecha1.1.xlsm", "Minh_mecha2.1.xlsm"]

        # Place an existing backup BOM in capnhat/old/ that MUST stay untouched
        keep_backup = m_dir / "capnhat" / "old" / "BOM_T10C2B3NL1_backup_20261113.xlsm"
        keep_backup.write_bytes(b"KEEP_ME_IN_OLD")

        # 1) Execute Undo with archive_master_bom=True (default Option A choice)
        plan = inspect_machine_undo_plan(m_dir, machine_code="T10C2B3NL1", model_name="LeoMFP")
        res = execute_undo_plans([plan], archive_master_bom=True)
        assert res.ok_codes == ["T10C2B3NL1"]
        assert res.errors == []
        assert res.moved_member_count == 2
        assert res.moved_plm_r3_count == 2
        assert res.archived_bom_count == 1

        assert (m_dir / "Chinh_mecha1.1.xlsm").exists()
        assert (m_dir / "Minh_mecha2.1.xlsm").exists()
        assert (m_dir / "PLM_T10C2B3NL1.xlsx").exists()
        assert (m_dir / "R3_T10C2B3NL1.xls").exists()
        assert not (m_dir / "BOM_T10C2B3NL1.xlsm").exists()
        assert keep_backup.exists()
        assert (m_dir / "phutrach").is_dir() and list((m_dir / "phutrach").iterdir()) == []
        assert (m_dir / "capnhat").is_dir()
        undo_boms = list((m_dir / "capnhat" / "old").glob("BOM_T10C2B3NL1_undo_*.xlsm"))
        assert len(undo_boms) == 1

        meta_after_undo = json.loads((m_dir / ".ssbom_project.json").read_text(encoding="utf-8"))
        assert meta_after_undo["step4_completed"] is False
        assert meta_after_undo["bom_output_file"] == ""
        assert "last_archived_files" not in meta_after_undo

        # 2) Test archive_master_bom=False -> keeps BOM_T10C2B3NL1.xlsm at root
        m_dir2 = tmp_path / "LeoPRT" / "DMT" / "2026.11" / "T10C183NL1"
        _populate_archived_machine_dir(m_dir2, "T10C183NL1", with_bom=True, with_backup=True)
        plan2 = inspect_machine_undo_plan(m_dir2)
        res2 = execute_undo_plans([plan2], archive_master_bom=False)
        assert res2.ok_codes == ["T10C183NL1"]
        assert res2.archived_bom_count == 0
        assert (m_dir2 / "BOM_T10C183NL1.xlsm").exists()
        assert (m_dir2 / "Chinh_mecha1.1.xlsm").exists()
        assert (m_dir2 / "PLM_T10C183NL1.xlsx").exists()
        assert (m_dir2 / "R3_T10C183NL1_10_11_2026.xls").exists()
        assert (m_dir2 / "capnhat" / "old" / "BOM_T10C183NL1_backup_20261113_115751.xlsm").exists()

    def test_preview_conflict_gate_blocks_locks_and_collisions(
        self, qapp: QApplication, tmp_path: Path
    ) -> None:
        m_dir = tmp_path / "LeoMFP" / "T10C2B3NL1"
        _populate_archived_machine_dir(m_dir, "T10C2B3NL1")

        # 1) Create an open Excel lock file inside phutrach/
        lock_file = m_dir / "phutrach" / "~$Chinh_mecha1.1.xlsm"
        lock_file.write_bytes(b"LOCK")

        dlg = BomSourceUndoDialog(
            initial_targets=[(m_dir, "T10C2B3NL1", "LeoMFP")],
            source_label="test",
            default_browse_dir=tmp_path,
        )
        try:
            assert dlg.btn_execute.isEnabled() is False
            assert dlg.conflict_frame.isHidden() is False
            assert dlg.radio_archive_bom.isChecked() is True

            # Remove lock file and click Rescan -> Execute unlocks!
            lock_file.unlink()
            dlg.btn_rescan.click()
            assert dlg.btn_execute.isEnabled() is True
            assert dlg.conflict_frame.isHidden() is True

            # 2) Now create a duplicate PLM file at root -> blocked at Preview and refused by executor!
            _make_plm_xlsx(m_dir / "PLM_T10C2B3NL1.xlsx")
            dlg.btn_rescan.click()
            assert dlg.btn_execute.isEnabled() is False
            assert dlg.conflict_frame.isHidden() is False

            bad_plan = inspect_machine_undo_plan(m_dir)
            assert bad_plan.has_conflict is True
            exec_res = execute_undo_plans([bad_plan], archive_master_bom=True)
            assert exec_res.ok_codes == []
            assert len(exec_res.errors) == 1
            assert (m_dir / "phutrach" / "Chinh_mecha1.1.xlsm").exists()
        finally:
            dlg.close()
            dlg.deleteLater()
            qapp.processEvents()

    def test_step4_kanban_undo_and_language_switch(
        self, qapp: QApplication, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        monkeypatch.setenv("SSBOM_DISABLE_EXCEL_COM", "1")
        monkeypatch.setattr(
            "src.reporting.form_ssbom_builder.is_unc_path_accessible", lambda *a, **k: False
        )
        monkeypatch.setattr(QMessageBox, "information", lambda *a, **k: QMessageBox.StandardButton.Ok)

        view = LeaderWorkspaceView(base_dir=tmp_path)
        dlg = None
        dlg2 = None
        i18n = get_i18n()
        orig_lang = i18n.current_language
        try:
            step1 = view.step1_widget
            step1.model_combo.setCurrentText("LeoMFP")
            step1.machine_table.setRowCount(0)
            step1._add_machine_row(code="T10C2B3EU1", model_name="LeoMFP")
            step1.sync_state_from_ui()

            m_dir = tmp_path / "LeoMFP" / "T10C2B3EU1"
            m_dir.mkdir(parents=True, exist_ok=True)
            view.state.machines[0].folder_path = m_dir
            _make_plm_xlsx(m_dir / "PLM_T10C2B3EU1.xlsx")
            _make_r3_xls(m_dir / "R3_T10C2B3EU1.xls")
            _make_member_xlsm(m_dir / "Chinh_mecha1.1.xlsm")
            _make_member_xlsm(m_dir / "Linh_mecha1.xlsm", part_code="302K902020")

            step4 = view.step4_widget
            step4.sync_machine_combo()
            step4._kanban_cards_by_code["T10C2B3EU1"].chk_select.setChecked(True)
            step4.execute_batch_master_bom(run_async=False)

            assert [c.status.machine_code for c in step4._kanban_created_cards] == ["T10C2B3EU1"]

            # Select T10C2B3EU1 and run Undo with archive_master_bom=True (via BomSourceUndoDialog)
            step4._kanban_cards_by_code["T10C2B3EU1"].chk_select.setChecked(True)
            dlg = BomSourceUndoDialog(
                initial_targets=[(m_dir, "T10C2B3EU1", "LeoMFP")],
                source_label="kanban",
                default_browse_dir=tmp_path,
                parent=step4,
            )
            assert dlg.btn_execute.isEnabled() is True
            dlg.btn_execute.click()
            assert dlg.undo_result is not None
            step4._finalize_undo_result(dlg.undo_result)

            assert [c.status.machine_code for c in step4._kanban_pending_cards] == ["T10C2B3EU1"]
            card = step4._kanban_cards_by_code["T10C2B3EU1"]
            assert card.status.has_master_bom is False
            assert card.status.has_plm is True
            assert card.status.has_r3 is True
            assert card.status.member_count == 2

            # Verify trilingual retranslation on Undo controls and live Undo dialog
            dlg2 = BomSourceUndoDialog(
                initial_targets=[(m_dir, "T10C2B3EU1", "LeoMFP")],
                source_label="",
                default_browse_dir=tmp_path,
                parent=step4,
            )
            seen_titles: set[str] = set()
            seen_exec_labels: set[str] = set()
            seen_opt_labels: set[str] = set()
            for lang_code in ("vi", "ja", "zh"):
                i18n.set_language(lang_code)
                step4.retranslate_ui()
                assert step4.btn_undo_sources.text().strip() != ""
                assert step4.btn_undo_external.text().strip() != ""
                title = dlg2.windowTitle().strip()
                exec_lbl = dlg2.btn_execute.text().strip()
                opt_lbl = dlg2.radio_archive_bom.text().strip()
                assert title != ""
                assert exec_lbl != ""
                assert opt_lbl != ""
                seen_titles.add(title)
                seen_exec_labels.add(exec_lbl)
                seen_opt_labels.add(opt_lbl)
            assert len(seen_titles) == 3
            assert len(seen_exec_labels) == 3
            assert len(seen_opt_labels) == 3
        finally:
            i18n.set_language(orig_lang)
            if dlg2 is not None:
                dlg2.close()
                dlg2.deleteLater()
            if dlg is not None:
                dlg.close()
                dlg.deleteLater()
            view.close()
            view.deleteLater()
            qapp.processEvents()
