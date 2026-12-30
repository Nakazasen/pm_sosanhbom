"""Focused unit tests for Round 3 (P2) fixes and carry-over polish items."""

from __future__ import annotations

import json
import os
import re
from pathlib import Path
from unittest.mock import MagicMock, patch
import xml.etree.ElementTree as ET
import zipfile

import openpyxl
import pytest

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from PyQt6.QtCore import QEvent  # noqa: E402
from PyQt6.QtWidgets import QApplication, QComboBox, QDateEdit, QFileDialog, QMessageBox  # noqa: E402

from src.core.bom_filter_manager import BOMFilterManager, DEFAULT_SHARED_DB_PATH  # noqa: E402
from src.core.jig_manager import Assessment4M, JIGManager  # noqa: E402
from src.core.member_database import MemberDatabaseManager  # noqa: E402
from src.core.model_pruner import ModelPruner, should_skip_bom_discovery_path  # noqa: E402
from src.core.models import ModelRule  # noqa: E402
from src.core.path_utils import CANONICAL_SO_SANH_BASE_DIR_UNC, clear_unc_host_cache  # noqa: E402
from src.gui.app import SSBOMMainWindow  # noqa: E402
from src.gui.bom_update_dialog import BOMUpdateDialog  # noqa: E402
from src.gui.bom_visual_builder_dialog import BOMVisualRuleBuilderDialog  # noqa: E402
from src.gui.cttt_total_quick_view_dialog import CtttTotalQuickViewDialog  # noqa: E402
from src.gui.leader_view import (  # noqa: E402
    LeaderWorkspaceView,
    MachineTarget,
    _clear_member_workbook_cache,
    _inspect_member_workbook_cached,
    _is_strict_canonical_plm_header,
    _quick_check_member_q2_ok,
    inspect_machine_project_dir,
)
from src.gui.member_roster_dialog import MemberRosterDialog  # noqa: E402
from src.gui.pcd_plan_dialog import DEFAULT_BOM_STORAGE_ROOT, DEFAULT_MEMBER_TEMPLATE  # noqa: E402
from src.gui.plm_download_dialog import PLMDownloadDialog, SO_SANH_BASE_DIR  # noqa: E402
from src.gui.standalone_bom_filter_dialog import StandaloneBOMFilterDialog  # noqa: E402
from src.gui.styles.theme_manager import ThemeManager, get_theme_manager  # noqa: E402
from src.reporting.form_ssbom_builder import DEFAULT_UNC_FORM_SSBOM_PATH  # noqa: E402
from src.services.machine_dict_service import MachineDictService  # noqa: E402
from src.services.pcd_plan_service import PCDPlanService  # noqa: E402

REPO_ROOT = Path(__file__).resolve().parents[2]


@pytest.fixture(scope="module")
def qapp() -> QApplication:
    app = QApplication.instance()
    if app is None:
        app = QApplication([])
    return app


def _flush_qt_deletes(app: QApplication) -> None:
    app.sendPostedEvents(None, int(QEvent.Type.DeferredDelete))
    app.processEvents()


def _make_canonical_14_plm(path: Path, extra_rows: list[list[object]] | None = None) -> Path:
    path.parent.mkdir(parents=True, exist_ok=True)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    ws.append([
        "Home", "Level", "Item Type", "Item Id", "Has Children", "Quantity",
        "1st Parts", "2nd BOM Flag", "Effectivity", "Projects List", "Item Name",
        "Notice No", "Revision", "Item Rev Status",
    ])
    rows = extra_rows or [
        [1, 0, "Parts", "ROOT01", "True", 1, "", "", "", "", "MAIN UNIT", "", "A", "Released"],
        [2, 1, "Parts", "ASSY01", "True", 1, "", "", "", "", "BOTTLE WASTE", "", "A", "Released"],
        [3, 2, "Parts", "CHILD01", "False", 1, "", "", "", "", "SUB PART", "", "A", "Released"],
    ]
    for r in rows:
        ws.append(r)
    wb.save(str(path))
    wb.close()
    return path


def _strip_xlsx_dimensions(xlsx_path: Path) -> None:
    """Remove <dimension .../> tags from worksheet XML so read_only=True yields max_row/max_column=None."""
    tmp_zip = xlsx_path.with_suffix(".nodim.zip")
    dim_re = re.compile(rb"<dimension\b[^>]*/>")
    with zipfile.ZipFile(xlsx_path, "r") as zin, zipfile.ZipFile(tmp_zip, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            raw = zin.read(item.filename)
            if item.filename.startswith("xl/worksheets/sheet") and item.filename.endswith(".xml"):
                raw = dim_re.sub(b"", raw)
            zout.writestr(item, raw)
    tmp_zip.replace(xlsx_path)


# =============================================================================
# P2.1 — LeaderWorkspaceView KPI, max_column=None, is_filtered, reset_workspace,
#        _download_executed, duplicate _sync_staff_machine_options
# =============================================================================


class TestP21LeaderView:
    def test_refresh_kpi_cards_uses_plm_r3_file_keys_and_excludes_excluded_machines(
        self, qapp: QApplication, tmp_path: Path
    ) -> None:
        clear_unc_host_cache()
        view = LeaderWorkspaceView(base_dir=tmp_path)
        try:
            d_ready = tmp_path / "110AAA1US0"
            d_partial = tmp_path / "110BBB1US0"
            d_excluded = tmp_path / "110CCC1US0"
            for d in (d_ready, d_partial, d_excluded):
                d.mkdir()
            (d_ready / "PLM_110AAA1US0.xlsx").write_bytes(b"plm")
            (d_ready / "R3_110AAA1US0_01_01_2026.xls").write_bytes(b"r3")
            (d_partial / "PLM_110BBB1US0.xlsx").write_bytes(b"plm")
            # Excluded machine has BOTH files but must NOT be counted in KPI totals
            (d_excluded / "PLM_110CCC1US0.xlsx").write_bytes(b"plm")
            (d_excluded / "R3_110CCC1US0_01_01_2026.xls").write_bytes(b"r3")

            view.state.base_dir = tmp_path
            view.state.machines = [
                MachineTarget(machine_code="110AAA1US0", folder_path=d_ready),
                MachineTarget(machine_code="110BBB1US0", folder_path=d_partial),
                MachineTarget(machine_code="110CCC1US0", folder_path=d_excluded, is_excluded=True),
            ]
            view.refresh_kpi_cards(allow_disk_probe=True)
            assert view.lbl_kpi_total_models.text() == "2"
            assert view.lbl_kpi_ready_models.text() == "1/2"

            # Offline UNC folder must fail-closed without error or blocking
            view.state.machines.append(
                MachineTarget(
                    machine_code="110OFF1US0",
                    folder_path=Path(r"\\offline_p2_kpi_host\share\110OFF1US0"),
                )
            )
            with patch("socket.create_connection", side_effect=OSError("offline")):
                view.refresh_kpi_cards(allow_disk_probe=True)
            assert view.lbl_kpi_total_models.text() == "3"
            assert view.lbl_kpi_ready_models.text() == "1/3"
        finally:
            view.close()
            view.deleteLater()
            qapp.processEvents()
            _flush_qt_deletes(qapp)

    def test_read_only_workbook_without_dimension_tags_succeeds(self, tmp_path: Path) -> None:
        _clear_member_workbook_cache()
        wb_path = tmp_path / "member_nodim.xlsx"
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "CTTT"
        ws["C1"] = "Part Code"
        ws["Q2"] = "OK"
        ws["C3"] = "3V20001010"
        ws["C4"] = "3V20001020"
        ws_msi = wb.create_sheet("MSI")
        ws_msi["A1"] = "Unit"
        ws_msi["A2"] = "DRUM"
        ws_lbl = wb.create_sheet("Label_7980_7990")
        ws_lbl["C1"] = "Code"
        ws_lbl["C2"] = "LBL01"
        wb.save(str(wb_path))
        wb.close()

        _strip_xlsx_dimensions(wb_path)

        # Sanity-check openpyxl actually reports None dimensions
        chk = openpyxl.load_workbook(wb_path, read_only=True, data_only=True)
        try:
            assert chk["CTTT"].max_column is None
            assert chk["CTTT"].max_row is None
            assert chk["MSI"].max_row is None
        finally:
            chk.close()

        assert _quick_check_member_q2_ok(wb_path) is True
        is_ok, items, msi, lbl, *_ = _inspect_member_workbook_cached(wb_path)
        assert is_ok is True
        assert items == 2
        assert msi == 1
        assert lbl == 1

    def test_is_filtered_heuristic_rejects_raw_and_accepts_canonical_14(
        self, qapp: QApplication, tmp_path: Path
    ) -> None:
        # 1. inspect_machine_project_dir must NOT mark raw PLM as filtered just because has_plm=True
        m_dir = tmp_path / "110RAW1US0"
        m_dir.mkdir()
        raw_2col = m_dir / "PLM_110RAW1US0.xlsx"
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["Level", "Item Id", "Extra"])
        ws.append([0, "110RAW1US0", "raw"])
        wb.save(str(raw_2col))
        wb.close()

        info = inspect_machine_project_dir(m_dir, "110RAW1US0", tmp_path)
        assert info["plm_file"] == raw_2col
        assert info["is_filtered"] is False

        # 2. Strict header helper rejects 2-col and 24-col raw TC exports, accepts 14-col canonical
        assert _is_strict_canonical_plm_header(["Level", "Item Id"]) is False
        assert _is_strict_canonical_plm_header([f"Col{i}" for i in range(24)]) is False
        assert _is_strict_canonical_plm_header([
            "Home", "Level", "Item Type", "Item Id", "Has Children", "Quantity",
            "1st Parts", "2nd BOM Flag", "Effectivity", "Projects List", "Item Name",
            "Notice No", "Revision", "Item Rev Status",
        ]) is True
        # 16 non-empty cols starting with Home..Item Id still rejected
        assert _is_strict_canonical_plm_header([
            "Home", "Level", "Item Type", "Item Id", "Has Children", "Quantity",
            "1st Parts", "2nd BOM Flag", "Effectivity", "Projects List", "Item Name",
            "Notice No", "Revision", "Item Rev Status", "Extra1", "Extra2",
        ]) is False

        # 3. Step 2 scan: 2-col raw stays False; canonical 14-col becomes True
        view = LeaderWorkspaceView(base_dir=tmp_path)
        try:
            view.state.machines = [MachineTarget(machine_code="110RAW1US0", folder_path=m_dir)]
            view.step2_widget.refresh_sourcing_table(async_scan=False, auto_route=False)
            assert view.state.machines[0].is_filtered is False

            _make_canonical_14_plm(raw_2col)
            view.step2_widget.refresh_sourcing_table(async_scan=False, auto_route=False)
            assert view.state.machines[0].is_filtered is True
        finally:
            view.close()
            view.deleteLater()
            qapp.processEvents()
            _flush_qt_deletes(qapp)

        # 4. Explicit backup folder marks inspect_machine_project_dir is_filtered=True
        bak = m_dir / "backup_before_standalone_filter"
        bak.mkdir()
        (bak / "PLM_110RAW1US0_orig.xlsx").write_bytes(b"bak")
        info_bak = inspect_machine_project_dir(m_dir, "110RAW1US0", tmp_path)
        assert info_bak["is_filtered"] is True

    def test_reset_workspace_mutates_state_in_place(self, qapp: QApplication, tmp_path: Path) -> None:
        ws = tmp_path / "CustomWS"
        ws.mkdir()
        view = LeaderWorkspaceView(base_dir=tmp_path)
        try:
            view.state.base_dir = ws
            view.state.machines.append(MachineTarget(machine_code="110XYZ1US0"))
            view.state.step1_completed = True
            view.state.step2_completed = True
            view.state.step3_completed = True
            view.state.step4_completed = True
            view.state.last_bom_file = ws / "BOM_110XYZ1US0.xlsm"
            view.current_result = object()
            view.last_report_path = ws / "report.xlsx"

            orig_state = view.state
            orig_machines_list = view.state.machines

            view.reset_workspace()

            assert view.state is orig_state
            assert view.state.machines is orig_machines_list
            assert view.step1_widget.state is orig_state
            assert view.step2_widget.state is orig_state
            assert view.step3_widget.state is orig_state
            assert view.step4_widget.state is orig_state
            assert view.state.machines == []
            assert view.state.staff_roster == []
            assert view.state.submissions == []
            assert view.state.step1_completed is False
            assert view.state.step4_completed is False
            assert view.state.last_bom_file is None
            assert view.state.base_dir == ws
            assert view.current_result is None
            assert view.last_report_path is None
        finally:
            view.close()
            view.deleteLater()
            qapp.processEvents()
            _flush_qt_deletes(qapp)

    def test_download_executed_guard_prevents_routing_unrelated_custom_folder_on_cancel(
        self, qapp: QApplication, tmp_path: Path
    ) -> None:
        ws = tmp_path / "WS"
        active_dir = ws / "1102Z42US0"
        custom_dir = tmp_path / "OldDownloads"
        active_dir.mkdir(parents=True)
        custom_dir.mkdir(parents=True)
        old_file = custom_dir / "PLM_1102Z42US0.xlsx"
        old_file.write_bytes(b"unrelated_old")

        view = LeaderWorkspaceView(base_dir=ws)
        try:
            view.step1_widget.machine_table.setRowCount(0)
            view.step1_widget._add_machine_row(code="1102Z42US0", model_name="Virgo")
            view.step1_widget.sync_state_from_ui()

            # Case 1: Dialog opened, custom folder chosen, closed WITHOUT downloading
            class _CanceledDlg:
                def __init__(self, **kwargs):
                    self.dest_dir = custom_dir
                    self._download_executed = False

                def exec(self):
                    return 0

                def deleteLater(self):
                    pass

            captured_calls: list[dict] = []
            real_route = view.step2_widget._auto_route_model_files_to_machine_dirs

            def _spy(*args, **kwargs):
                captured_calls.append(kwargs)
                return real_route(*args, **kwargs)

            with patch("src.gui.plm_download_dialog.PLMDownloadDialog", _CanceledDlg), \
                 patch.object(view.step2_widget, "_auto_route_model_files_to_machine_dirs", side_effect=_spy):
                view.step2_widget._open_download_dialog()

            assert len(captured_calls) == 1
            assert captured_calls[0]["extra_source_dirs"] is None
            assert old_file.is_file()
            assert not (active_dir / "PLM_1102Z42US0.xlsx").exists()

            # Case 2: Download DID execute (even when dialog closed with X -> exec() returns 0)
            class _ExecutedDlg:
                def __init__(self, **kwargs):
                    self.dest_dir = custom_dir
                    self._download_executed = True

                def exec(self):
                    return 0

                def deleteLater(self):
                    pass

            captured_calls.clear()
            with patch("src.gui.plm_download_dialog.PLMDownloadDialog", _ExecutedDlg), \
                 patch.object(view.step2_widget, "_auto_route_model_files_to_machine_dirs", side_effect=_spy):
                view.step2_widget._open_download_dialog()

            assert len(captured_calls) == 1
            assert captured_calls[0]["extra_source_dirs"] == [custom_dir]
            assert (active_dir / "PLM_1102Z42US0.xlsx").is_file()
        finally:
            view.close()
            view.deleteLater()
            qapp.processEvents()
            _flush_qt_deletes(qapp)

    def test_plm_download_dialog_initial_flag_and_progress_bar_height(
        self, qapp: QApplication, tmp_path: Path
    ) -> None:
        dlg = PLMDownloadDialog(default_dir=tmp_path)
        try:
            assert dlg._download_executed is False
            assert 14 <= dlg.progress_bar.maximumHeight() <= 16  # the app theme adds a 1px border
            assert dlg.progress_bar.minimumHeight() == 14
        finally:
            dlg.close()
            dlg.deleteLater()
            qapp.processEvents()
            _flush_qt_deletes(qapp)

    def test_step1_populate_defaults_calls_sync_staff_once(
        self, qapp: QApplication, tmp_path: Path
    ) -> None:
        view = LeaderWorkspaceView(base_dir=tmp_path)
        try:
            with patch.object(
                view.step1_widget,
                "_sync_staff_machine_options",
                wraps=view.step1_widget._sync_staff_machine_options,
            ) as spy_sync:
                view.step1_widget._populate_defaults()
            assert spy_sync.call_count == 1
        finally:
            view.close()
            view.deleteLater()
            qapp.processEvents()
            _flush_qt_deletes(qapp)


# =============================================================================
# P2.2 — ModelPruner & StandaloneBOMFilterDialog exclusions + layout + rescan
# =============================================================================


class TestP22BomDiscoveryAndPruner:
    def test_prune_directory_excludes_backups_and_preserves_subfolders(self, tmp_path: Path) -> None:
        src_root = tmp_path / "old" / "scan_root"  # ancestor named 'old' must NOT skip children!
        out_root = tmp_path / "output"
        f_a = _make_canonical_14_plm(src_root / "ModelA" / "PLM_01.xlsx")
        f_b = _make_canonical_14_plm(src_root / "ModelB" / "PLM_01.xlsx")

        # Decoy folders that MUST be excluded
        for excl in (
            "backup_before_iris2024_filter",
            "backup_before_filter",
            "backup_before_second_source_filter",
            "backupTC14full",
            "capnhat",
            "phutrach",
            "SecondSource",
            "second_source",
            "old",
        ):
            _make_canonical_14_plm(src_root / excl / "PLM_decoy.xlsx")
        # Temp & already-filtered files that MUST be excluded
        (src_root / "~$PLM_lock.xlsx").write_bytes(b"tmp")
        (src_root / ".~PLM_tmp.xlsx").write_bytes(b"tmp")
        _make_canonical_14_plm(src_root / "PLM_done_filtered.xlsx")

        assert should_skip_bom_discovery_path(f_a, root_dir=src_root) is False
        assert should_skip_bom_discovery_path(src_root / "backup_before_leo_filter" / "PLM_x.xlsx", root_dir=src_root) is True

        pruner = ModelPruner()
        rule = ModelRule(item_name="BOTTLE WASTE", match_mode="Full_name")
        results = pruner.prune_directory(
            src_root,
            rules=[rule],
            recursive=True,
            create_backup=False,
            output_dir=out_root,
        )
        processed_inputs = {Path(r["input_path"]).resolve() for r in results}
        assert processed_inputs == {f_a.resolve(), f_b.resolve()}
        assert (out_root / "ModelA" / "PLM_01.xlsx").is_file()
        assert (out_root / "ModelB" / "PLM_01.xlsx").is_file()

    def test_standalone_filter_dialog_excludes_backups_and_preserves_full_paths_on_rescan(
        self, qapp: QApplication, tmp_path: Path
    ) -> None:
        mgr = BOMFilterManager(base_dir=tmp_path, remote_db_path=tmp_path / "m.db")
        scan_dir = tmp_path / "boms"
        valid_f = _make_canonical_14_plm(scan_dir / "110A" / "PLM_110A.xlsx")
        _make_canonical_14_plm(scan_dir / "backup_before_virgo_filter" / "PLM_bak.xlsx")
        _make_canonical_14_plm(scan_dir / "capnhat" / "old" / "PLM_old.xlsx")
        _make_canonical_14_plm(scan_dir / "phutrach" / "PLM_eng.xlsx")
        _make_canonical_14_plm(scan_dir / "SecondSource" / "PLM_ss.xlsx")
        (scan_dir / ".~PLM_temp.xlsx").write_bytes(b"x")

        dlg = StandaloneBOMFilterDialog(initial_model="Virgo", filter_manager=mgr)
        try:
            # Folder mode recursive scan
            dlg.rb_mode_folder.setChecked(True)
            dlg.chk_recursive.setChecked(True)
            dlg.txt_source_path.setText(str(scan_dir))
            dlg._scan_folder_files()
            assert [p.resolve() for p in dlg.detected_files] == [valid_f.resolve()]

            # File mode browse preserves full path and rescan keeps file
            dlg.rb_mode_files.setChecked(True)
            with patch.object(QFileDialog, "getOpenFileNames", return_value=([str(valid_f)], "")):
                dlg._on_browse()
            assert str(valid_f) in dlg.txt_source_path.text()
            assert len(dlg.detected_files) == 1
            dlg._on_rescan()
            assert [p.resolve() for p in dlg.detected_files] == [valid_f.resolve()]

            # Even if user text only contains bare filename, fallback matches cached full path
            dlg.txt_source_path.setText(valid_f.name)
            dlg._on_rescan()
            assert [p.resolve() for p in dlg.detected_files] == [valid_f.resolve()]
        finally:
            dlg.close()
            dlg.deleteLater()
            qapp.processEvents()
            _flush_qt_deletes(qapp)


# =============================================================================
# P2.3 — BOMVisualRuleBuilderDialog async load + search debounce
# =============================================================================


class TestP23VisualBuilderAsyncAndDebounce:
    def test_async_load_and_debounced_search(self, qapp: QApplication, tmp_path: Path) -> None:
        mgr = BOMFilterManager(base_dir=tmp_path, remote_db_path=tmp_path / "vb.db")
        plm = _make_canonical_14_plm(tmp_path / "PLM_Virgo_01.xlsx")
        dlg = BOMVisualRuleBuilderDialog(initial_model="Virgo", filter_manager=mgr)
        try:
            dlg._load_file(plm, async_load=True)
            assert dlg._load_scan_ctrl.wait_for_idle(timeout_s=5.0) is True
            assert dlg._snapshot_save_ctrl.wait_for_idle(timeout_s=5.0) is True
            assert dlg.raw_tree is not None
            assert dlg.tree_widget.topLevelItemCount() >= 1
            assert dlg._is_busy_io is False
            assert dlg._has_wait_cursor is False

            # Enable debounce explicitly and confirm keystroke starts timer without immediate filter
            dlg._debounce_search_async = True
            assert 200 <= dlg._search_debounce_timer.interval() <= 300
            with patch.object(dlg, "_apply_tree_filters", wraps=dlg._apply_tree_filters) as spy_flt:
                dlg.txt_search.setText("BOTTLE")
                assert spy_flt.call_count == 0
                assert dlg._search_debounce_timer.isActive() is True
                # Pressing Enter (_on_search_next) flushes pending debounce immediately
                dlg._on_search_next()
                assert spy_flt.call_count == 1
                assert dlg._search_debounce_timer.isActive() is False
        finally:
            dlg.close()
            assert dlg._search_debounce_timer.isActive() is False
            dlg.deleteLater()
            qapp.processEvents()
            _flush_qt_deletes(qapp)


# =============================================================================
# P2.4 — wb.close() inside try...finally + keep_vba for .xlsm
# =============================================================================


class TestP24WorkbookCloseAndKeepVba:
    def test_pcd_plan_service_closes_workbook_before_com_fallback(self, tmp_path: Path) -> None:
        fake_plan = tmp_path / "plan.xlsx"
        fake_plan.write_bytes(b"placeholder")
        fake_ws = MagicMock()
        fake_ws.iter_rows.side_effect = RuntimeError("corrupt stream")
        fake_wb = MagicMock()
        fake_wb.sheetnames = ["詳細日程"]
        fake_wb.__getitem__.return_value = fake_ws

        svc = PCDPlanService(base_dir=tmp_path)
        with patch("src.services.pcd_plan_service.check_file_accessible", return_value=(True, "")), \
             patch("openpyxl.load_workbook", return_value=fake_wb), \
             patch.object(svc, "_read_via_excel_com", return_value=("詳細日程", [["h1", "h2", "h3", "Material", "", "", "", "History"]])):
            svc.parse_plan_file(fake_plan)
        fake_wb.close.assert_called_once()

    def test_member_database_closes_wb_on_error(self, tmp_path: Path) -> None:
        excel = tmp_path / "members.xlsx"
        excel.write_bytes(b"placeholder")
        fake_wb = MagicMock()
        fake_wb.sheetnames = ["DS KDTVN"]
        fake_wb.__getitem__.side_effect = RuntimeError("boom")

        db = MemberDatabaseManager(base_dir=tmp_path, remote_db_path=tmp_path / "m.db")
        with patch("openpyxl.load_workbook", return_value=fake_wb):
            db.import_from_excel(excel)
        assert fake_wb.close.call_count == 1

        fake_wb2 = MagicMock()
        fake_wb2.sheetnames = ["DS KDTVN"]
        fake_wb2.__getitem__.side_effect = RuntimeError("boom_export")
        with patch("openpyxl.load_workbook", return_value=fake_wb2):
            ok, _ = db.export_to_excel(excel)
        assert ok is False
        assert fake_wb2.close.call_count == 1

    def test_machine_dict_and_jig_manager_keep_vba_and_close_on_error(self, tmp_path: Path) -> None:
        xlsm_dict = tmp_path / "dict.xlsm"
        xlsm_dict.write_bytes(b"placeholder")
        fake_wb = MagicMock()
        fake_wb.sheetnames = ["Master"]
        fake_wb.__getitem__.side_effect = RuntimeError("fail_midway")

        svc = MachineDictService(excel_path=xlsm_dict)
        svc._is_loaded = True
        svc._machines = []
        with patch("openpyxl.load_workbook", return_value=fake_wb) as m_load:
            svc.add_model_name("NewTestModel")
        _, kwargs = m_load.call_args
        assert kwargs.get("keep_vba") is True
        fake_wb.close.assert_called_once()

        xlsm_jig = tmp_path / "BOM_110A.xlsm"
        xlsm_jig.write_bytes(b"placeholder")
        fake_jwb = MagicMock()
        fake_jwb.sheetnames = ["List JIG"]
        fake_jwb.__getitem__.side_effect = RuntimeError("fail_jig")
        jm = JIGManager()
        with patch("openpyxl.load_workbook", return_value=fake_jwb) as m_jload:
            ok = jm.write_4m_assessment(xlsm_jig, Assessment4M())
        assert ok is False
        assert m_jload.call_args.kwargs.get("keep_vba") is True
        fake_jwb.close.assert_called_once()


# =============================================================================
# P2.5 & P2.6 — app.py context, empty [] export, theme disconnect, no shell=True
# =============================================================================


class TestP25AndP26DialogsAndSecurity:
    def test_app_open_bom_update_passes_valid_dir_and_collects_xlsx(
        self, qapp: QApplication, tmp_path: Path
    ) -> None:
        ws = tmp_path / "WS_App"
        ws.mkdir()
        with patch.object(SSBOMMainWindow, "_check_updates_silent"):
            win = SSBOMMainWindow(base_dir=ws)
        try:
            captured: dict = {}

            class _FakeUpdateDlg:
                def __init__(self, **kwargs):
                    captured.update(kwargs)

                def exec(self):
                    return 0

                def deleteLater(self):
                    pass

            with patch("src.gui.bom_update_dialog.BOMUpdateDialog", _FakeUpdateDlg):
                win.open_bom_update_dialog()
            assert captured["initial_dir"] == ws

            # Support both BOM_{code}.xlsm and BOM_{code}.xlsx in _collect_bom_dialog_context
            m_dir = tmp_path / "MemberMachine"
            m_dir.mkdir()
            bom_xlsx = m_dir / "BOM_110X1US0.xlsx"
            bom_xlsx.write_bytes(b"xlsx")
            win.member_view.current_machine_dir = m_dir
            win.member_view.machine_code = "110X1US0"
            win.leader_view.state.last_bom_file = None
            bom_file, _, _ = win._collect_bom_dialog_context()
            assert bom_file == bom_xlsx
        finally:
            win.close()
            win.deleteLater()
            qapp.processEvents()
            _flush_qt_deletes(qapp)

    def test_cttt_quick_view_empty_filtered_rows_exports_empty_list_not_none(
        self, qapp: QApplication, tmp_path: Path
    ) -> None:
        dlg = CtttTotalQuickViewDialog(bom_path=None)
        try:
            dlg.report = MagicMock()
            dlg._filtered_rows = []
            out_file = str(tmp_path / "empty_export.xlsx")
            with patch.object(QFileDialog, "getSaveFileName", return_value=(out_file, "")), \
                 patch.object(QMessageBox, "information"), \
                 patch("src.gui.cttt_total_quick_view_dialog.export_cttt_total_analysis_to_excel", return_value=out_file) as m_exp:
                dlg._on_export_excel()
            assert m_exp.called
            assert m_exp.call_args.kwargs["rows_to_export"] == []
            assert m_exp.call_args.kwargs["rows_to_export"] is not None
        finally:
            dlg.close()
            dlg.deleteLater()
            qapp.processEvents()
            _flush_qt_deletes(qapp)

    def test_bom_update_and_member_roster_disconnect_theme_changed_on_close(
        self, qapp: QApplication, tmp_path: Path
    ) -> None:
        tm = get_theme_manager()
        upd = BOMUpdateDialog()
        with patch.object(upd, "_apply_theme_styles") as spy_upd:
            upd.close()
            tm.theme_changed.emit("dark")
            spy_upd.assert_not_called()
        upd.deleteLater()

        roster = MemberRosterDialog(base_dir=tmp_path, remote_db_path=tmp_path / "r.db")
        with patch.object(roster, "_on_theme_changed") as spy_ros:
            roster.close()
            tm.theme_changed.emit("light")
            spy_ros.assert_not_called()
        roster.deleteLater()
        qapp.processEvents()

    def test_no_shell_true_anywhere_in_src_and_roster_uses_startfile(
        self, qapp: QApplication, tmp_path: Path
    ) -> None:
        offenders: list[str] = []
        for py in (REPO_ROOT / "src").rglob("*.py"):
            text = py.read_text(encoding="utf-8", errors="ignore")
            for idx, line in enumerate(text.splitlines(), 1):
                if "shell=True" in line or '["start"' in line or "['start'" in line:
                    offenders.append(f"{py.relative_to(REPO_ROOT)}:{idx}: {line.strip()}")
        assert offenders == [], f"Found forbidden shell=True / cmd start: {offenders}"

        excel = tmp_path / "roster.xlsx"
        excel.write_bytes(b"ok")
        roster = MemberRosterDialog(base_dir=tmp_path, remote_db_path=tmp_path / "r2.db")
        try:
            with patch.object(roster.db_manager, "get_member_excel_path", return_value=excel), \
                 patch("os.startfile") as m_start:
                roster._on_open_excel_clicked()
            m_start.assert_called_once_with(str(excel))
        finally:
            roster.close()
            roster.deleteLater()
            qapp.processEvents()
            _flush_qt_deletes(qapp)


# =============================================================================
# P2.7, P2.8, P2.9 — QSS down-arrow, mnemonic &&, FQDN defaults, release.json
# =============================================================================


class TestP27ToP29StylesLocalesAndRelease:
    def test_qss_down_arrow_rules_and_svg_resolution(
        self, qapp: QApplication, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        styles_dir = REPO_ROOT / "src" / "gui" / "styles"
        icons_dir = REPO_ROOT / "src" / "gui" / "assets" / "icons"
        for svg_name in ("chevron-down-light.svg", "chevron-down-dark.svg", "chevron-down-disabled.svg"):
            svg_p = icons_dir / svg_name
            assert svg_p.is_file(), f"Missing {svg_p}"
            root = ET.parse(svg_p).getroot()
            assert root.tag.endswith("svg")
            assert root.attrib.get("viewBox") == "0 0 24 24"

        for fname in ("light_theme.qss", "dark_theme.qss"):
            raw = (styles_dir / fname).read_text(encoding="utf-8")
            assert "QComboBox::down-arrow" in raw
            assert "QDateEdit::down-arrow" in raw

        # Change CWD to tmp_path to simulate launching outside repo root / PyInstaller onedir
        monkeypatch.chdir(tmp_path)
        tm = ThemeManager(config_path=tmp_path / "settings.json", apply_stylesheet=False)
        for mode in ("light", "dark"):
            resolved_qss = tm.get_stylesheet(mode)
            assert 'url("src/gui/assets/icons/' not in resolved_qss
            urls = re.findall(r'url\("([^"]+\.svg)"\)', resolved_qss)
            assert len(urls) >= 4
            for u in urls:
                assert Path(u).is_file(), f"Unresolved QSS SVG path: {u}"

            cb = QComboBox()
            de = QDateEdit()
            cb.setStyleSheet(resolved_qss)
            de.setStyleSheet(resolved_qss)
            cb.deleteLater()
            de.deleteLater()
        _flush_qt_deletes(qapp)

    def test_mnemonic_ampersands_escaped_and_non_mnemonic_preserved(self) -> None:
        single_amp_re = re.compile(r"(?<!&)&(?!&)(?!(?:amp|lt|gt|quot|apos|nbsp|#\d+|#x[0-9a-fA-F]+);)")
        mnemonic_keys = [
            "app.action.bom_update",
            "app.action.rev_list_compare",
            "bom_update.btn_run_both",
            "bom_visual.group_toolbar",
            "bom_visual.group_tree",
            "bom_visual.tab_tree",
            "cttt_quick_view.grp_drill_ref",
            "leader.model_mgr.grp_model",
            "leader.step2.btn_filter_bom",
            "leader.step4.btn_rev_list_compare",
            "leader.step4.btn_update_both",
            "leader.step4.undo_opt_keep_bom",
            "member.btn_load_refs",
            "member.btn_self_check",
            "member_roster.btn_sync",
            "pcd_plan.btn_execute",
            "pcd_plan.group_actions",
            "pcd_plan.group_results",
            "plm_download.btn_scan",
            "plm_download.chk_iris_second_source",
            "plm_download.chk_sap_auto_logout",
            "plm_download.step2_title",
            "settings.tab.email",
            "settings.tab.paths",
            "settings.templates.group_title",
            "settings.ui.group_title",
            "standalone_filter.group_config",
            "step1_title",
            "step3_title",
            "update_dialog.btn_update_now",
        ]
        non_mnemonic_keys = [
            "app.action.bom_update_tooltip",
            "plm_download.title",
            "plm_download.guide_steps_html",
            "leader.kpi.ready_models_sub",
            "update_dialog.notes_label",
        ]

        catalogs: dict[str, dict[str, str]] = {}
        for lang in ("vi", "ja", "zh"):
            p = REPO_ROOT / "locales" / f"{lang}.json"
            raw = p.read_bytes()
            assert raw.count(b"\n") == raw.count(b"\r\n"), f"{lang}.json must use CRLF line endings"
            data = json.loads(raw.decode("utf-8"))
            assert list(data.keys()) == sorted(data.keys()), f"{lang}.json keys must be sorted A-Z"
            catalogs[lang] = data
            for k in mnemonic_keys:
                assert not single_amp_re.search(data[k]), f"Unescaped single '&' in {lang}:{k} -> {data[k]!r}"

        assert set(catalogs["vi"].keys()) == set(catalogs["ja"].keys()) == set(catalogs["zh"].keys())
        for k in non_mnemonic_keys:
            assert "&&" not in catalogs["vi"][k], f"Non-mnemonic key vi:{k} was over-escaped!"

    def test_default_unc_constants_use_fqdn_and_release_notes_limit(self) -> None:
        for const in (
            DEFAULT_SHARED_DB_PATH,
            CANONICAL_SO_SANH_BASE_DIR_UNC,
            DEFAULT_BOM_STORAGE_ROOT,
            DEFAULT_MEMBER_TEMPLATE,
            str(SO_SANH_BASE_DIR),
            DEFAULT_UNC_FORM_SSBOM_PATH,
        ):
            assert str(const).lower().startswith(r"\\fstvn01.kdtvn.local\data"), f"Expected FQDN UNC, got {const}"

        rel = json.loads((REPO_ROOT / "release.json").read_text(encoding="utf-8"))
        assert f"v{rel['version']}" in rel["notes"]
        assert 100 < len(rel["notes"]) <= 1950
        assert len(rel["notes"]) <= 2000
        assert rel["notes"].strip()
