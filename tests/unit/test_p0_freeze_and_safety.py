"""Unit tests verifying Round 1 (P0) UX freeze elimination & file-safety fixes.

Covers:
- P0.1: Hardened UNC accessibility probe, safe_dialog_start_dir across 34/34 QFileDialog calls,
        debounced textChanged without SMB I/O, bounded os.scandir MachineDirIndex (no .rglob()),
        unified single-pass openpyxl cache, QThreadPool + monotonic generation_id cancellation,
        and BOMUpdateDialog safe typing / no core_7 T10<->110 mixing / single browse scan.
- P0.2: Strict separation between app_install_dir and workspace_root (config/ & SQLite cache
        never touch UNC), removal of 'temp'/'tmp' heuristic, and workspace_root routing in
        trigger_batch_reconciliation() / trigger_consolidated_report().
- P0.3: .xlsm VBA preservation, macroEnabled Content_Types, atomic writes, MSI/Label stale-row
        clearing, ~$ lock-file skipping, PCDPlanScanDialog non-overwrite + QThread worker,
        and BOMWorkspaceRouter safe replace() without pre-unlink data loss.
- P0.4: Zero SMB storms on on_theme_changed() and retranslate_ui(), no silent edit_sap_plant
        override on language switch, and modal dialog i18n/theme unsubscribe on close/done.
"""

from __future__ import annotations

import os
from pathlib import Path
import threading
import time
from unittest.mock import MagicMock, patch
import zipfile

import openpyxl
import pytest
from PyQt6.QtWidgets import QApplication, QMessageBox, QTableWidgetItem

from src.core import path_utils
from src.core.member_database import MemberDatabaseManager, get_member_database_manager
from src.core.path_utils import (
    clear_unc_host_cache,
    get_app_base_dir,
    is_incomplete_unc_path,
    is_unc_path_accessible,
    resolve_accessible_unc_path,
    safe_dialog_start_dir,
)
from src.gui.async_scan import GenerationalScanController
from src.gui.bom_update_dialog import BOMUpdateDialog
from src.gui.leader_view import (
    LeaderWorkspaceView,
    MachineDirIndex,
    MachineTarget,
    ResumeProjectDialog,
    resolve_existing_machine_dir,
)
from src.gui.member_view import MemberWorkspaceView
from src.gui.pcd_plan_dialog import PCDPlanScanDialog
from src.gui.plm_download_dialog import BOMScanDialog, PLMDownloadDialog
from src.services.bom_workspace_router import BOMWorkspaceRouter
from src.ui.i18n import get_i18n


_QAPP_KEEPALIVE: QApplication | None = None


@pytest.fixture(scope="session")
def qapp() -> QApplication:
    global _QAPP_KEEPALIVE
    app = QApplication.instance()
    if app is None:
        app = QApplication([])
    _QAPP_KEEPALIVE = app
    yield app
    app.processEvents()


def _make_xlsm_with_vba(path: Path, *, with_q2_ok: bool = False) -> None:
    """Create a valid .xlsm archive containing a dummy xl/vbaProject.bin marker."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "CTTT"
    ws.append(["Header"] * 17)
    ws.append(["Unit", "Page", "Code", "Name", "Qty", "Owner"] + [""] * 10 + ["OK" if with_q2_ok else None])
    ws.append(["LSU", "01", "PART001", "Laser Unit", 1, "Son_mecha1"])
    ws_msi = wb.create_sheet("MSI")
    ws_msi.append(["Barcode", "UnitCode", "UnitName", "MSI3", "S", "A", "P", "V", "L", "Owner", "Res", "Note"])
    ws_msi.append(["OLD_BC_1", "U1", "N1", "AAA", "", "", "", "", "", "", "", ""])
    ws_msi.append(["STALE_BC_2", "U2", "N2", "BBB", "", "", "", "", "", "", "", ""])
    ws_lbl = wb.create_sheet("Label_7980_7990")
    ws_lbl.append(["Col"] * 12)
    ws_lbl.append(["7980", "01", "OLD_LBL_1", "Spec1", "1", "Son_mecha1", "", "", "", "", "", ""])
    ws_lbl.append(["7980", "02", "STALE_LBL_2", "Spec2", "1", "Son_mecha1", "", "", "", "", "", ""])
    raw_xlsx = path.with_suffix(".seed.xlsx")
    wb.save(raw_xlsx)
    wb.close()

    xlsx_ct = b"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"
    xlsm_ct = b"application/vnd.ms-excel.sheet.macroEnabled.main+xml"
    with zipfile.ZipFile(raw_xlsx, "r") as zin, zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zout:
        for info in zin.infolist():
            data = zin.read(info.filename)
            if info.filename == "[Content_Types].xml":
                data = data.replace(xlsx_ct, xlsm_ct)
                if b"vbaProject.bin" not in data:
                    data = data.replace(
                        b"</Types>",
                        b'<Override PartName="/xl/vbaProject.bin" '
                        b'ContentType="application/vnd.ms-office.vbaProject"/></Types>',
                    )
            elif info.filename == "xl/_rels/workbook.xml.rels" and b"vbaProject.bin" not in data:
                data = data.replace(
                    b"</Relationships>",
                    b'<Relationship Id="rId999" '
                    b'Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" '
                    b'Target="vbaProject.bin"/></Relationships>',
                )
            zout.writestr(info, data)
        zout.writestr("xl/vbaProject.bin", b"DUMMY_VBA_PROJECT_PAYLOAD_12345")
    raw_xlsx.unlink()


# =============================================================================
# P0.1: UNC Reachability, safe_dialog_start_dir, Debounce, Index & Async Scans
# =============================================================================

class TestP01PathUtilsAndDialogs:
    def test_incomplete_unc_rejected_without_socket_probe(self) -> None:
        clear_unc_host_cache()
        for partial in (r"\\", r"\\f", r"\\fstvn01", r"\\fstvn01\\", "//fstvn01", ""):
            if partial:
                assert is_incomplete_unc_path(partial) is True
            with patch("socket.create_connection") as mock_conn:
                assert is_unc_path_accessible(partial, timeout=0.1) is False
                assert resolve_accessible_unc_path(partial, timeout=0.1) is None
                mock_conn.assert_not_called()

    def test_unc_cache_case_insensitive_and_inflight_dedup(self) -> None:
        clear_unc_host_cache()
        calls: list[str] = []
        gate = threading.Event()

        def slow_fail(addr, timeout=None):
            calls.append(addr[0])
            gate.wait(timeout=0.25)
            raise OSError("unreachable")

        with patch("socket.create_connection", side_effect=slow_fail):
            results: list[bool] = []
            threads = [
                threading.Thread(
                    target=lambda h=name: results.append(is_unc_path_accessible(f"\\\\{h}\\share\\dir", timeout=0.4))
                )
                for name in ("TestHost", "testhost", "TESTHOST", "tEsThOsT")
            ]
            for th in threads:
                th.start()
            time.sleep(0.05)
            gate.set()
            for th in threads:
                th.join(timeout=2.0)

        assert results == [False, False, False, False]
        assert len(calls) == 1

        # Subsequent mixed-case check must hit cache with 0 extra socket calls
        with patch("socket.create_connection") as mock_conn:
            assert is_unc_path_accessible(r"\\TESTHOST\other_share", timeout=0.1) is False
            mock_conn.assert_not_called()

    def test_short_netbios_vs_fqdn_consistency(self) -> None:
        clear_unc_host_cache()

        class _DummySock:
            def __enter__(self):
                return self

            def __exit__(self, *args):
                return False

        def only_fqdn(addr, timeout=None):
            if addr[0].lower() == "fstvn01.kdtvn.local":
                return _DummySock()
            raise OSError("short netbios blocked")

        with patch("socket.create_connection", side_effect=only_fqdn):
            # Exact-host probe MUST NOT falsely report short hostname as accessible
            assert is_unc_path_accessible(r"\\fstvn01\Data\folder", timeout=0.2) is False
            # Cross-factory resolver rewrites to the reachable FQDN consistently
            resolved = resolve_accessible_unc_path(r"\\fstvn01\Data\folder", timeout=0.2)
            assert resolved == r"\\fstvn01.kdtvn.local\Data\folder"
            assert is_unc_path_accessible(resolved, timeout=0.2) is True

    def test_safe_dialog_start_dir_guards_offline_and_preserves_save_filename(self, tmp_path: Path) -> None:
        clear_unc_host_cache()
        fb = tmp_path / "fallback"
        fb.mkdir()
        with patch("socket.create_connection", side_effect=OSError("offline")):
            assert safe_dialog_start_dir(r"\\fstvn01", fallback=fb) == str(fb)
            assert safe_dialog_start_dir(r"\\offline_host\share\dir", fallback=fb) == str(fb)
            assert safe_dialog_start_dir(r"\\offline_host\share\dir") == ""
            save_path = safe_dialog_start_dir(
                r"\\offline_host\share\dir\report.xlsx",
                fallback=fb,
                allow_filename=True,
            )
            assert save_path == str(fb / "report.xlsx")
            assert safe_dialog_start_dir(
                r"\\offline_host\share\dir\report.xlsx",
                allow_filename=True,
            ) == "report.xlsx"

    def test_all_qfiledialog_calls_in_gui_are_wrapped_and_no_rglob_in_leader_view(self) -> None:
        gui_root = Path("src/gui")
        total = 0
        unwrapped: list[str] = []
        for p in sorted(gui_root.rglob("*.py")):
            lines = p.read_text(encoding="utf-8").splitlines()
            for i, line in enumerate(lines, 1):
                if "QFileDialog.get" in line:
                    total += 1
                    ctx = "\n".join(lines[max(0, i - 7) : min(len(lines), i + 6)])
                    if "safe_dialog_start_dir" not in ctx:
                        unwrapped.append(f"{p.name}:{i}")
        assert total == 34
        assert unwrapped == []

        leader_lines = (gui_root / "leader_view.py").read_text(encoding="utf-8").splitlines()
        code_rglobs = [
            f"L{i}: {l.strip()}"
            for i, l in enumerate(leader_lines, 1)
            if ".rglob(" in l and not l.strip().startswith(("#", '"""'))
        ]
        assert code_rglobs == []


class TestP01IndexDebounceAndAsync:
    def test_machine_dir_index_scans_once_and_skips_junk_dirs(self, tmp_path: Path) -> None:
        # Build 4 models x 2 stages x 2 months plus skipped backup/data/old folders
        for mod in ("Leo", "Virgo", "Iris2024", "Spica"):
            for stage in ("MP", "DMT"):
                for ym in ("2026.10", "2026.11"):
                    (tmp_path / mod / stage / ym).mkdir(parents=True)
        (tmp_path / "backup_before_iris2024_filter" / "110MISS001").mkdir(parents=True)
        (tmp_path / "backup_before_iris2024_filter" / "110MISS001" / "dummy.xlsx").write_bytes(b"x")
        (tmp_path / "data" / "110MISS001").mkdir(parents=True)
        (tmp_path / "data" / "110MISS001" / "dummy.xlsx").write_bytes(b"x")
        (tmp_path / "old" / "110MISS001").mkdir(parents=True)
        (tmp_path / "old" / "110MISS001" / "dummy.xlsx").write_bytes(b"x")
        leo_hit = tmp_path / "Leo" / "DMT" / "2026.11" / "T10C2G2US1"
        leo_hit.mkdir(parents=True)

        scandir_calls: list[str] = []
        real_scandir = os.scandir

        def counting_scandir(path="."):
            scandir_calls.append(str(path).lower())
            return real_scandir(path)

        with patch("os.scandir", side_effect=counting_scandir):
            idx = MachineDirIndex(tmp_path)
            # Hit Leo family variant without scanning ("Leo", "LEO") twice
            assert resolve_existing_machine_dir(tmp_path, "Leo 25", "T10C2G2US1", dir_index=idx) == leo_hit
            leo_root_key = str(tmp_path / "Leo").lower()
            assert scandir_calls.count(leo_root_key) == 1

            # Missing codes across 10 rows trigger cross-model walk only ONCE, skipping backup/data/old
            for i in range(10):
                assert resolve_existing_machine_dir(tmp_path, "Virgo", f"110MISS{i:03d}", dir_index=idx) is None
            first_total = len(scandir_calls)
            assert resolve_existing_machine_dir(tmp_path, "Spica", "110MISS999", dir_index=idx) is None
            assert len(scandir_calls) == first_total
            assert not any("backup_before_" in c for c in scandir_calls)
            assert not any(c.endswith("\\data") or c.endswith("/data") for c in scandir_calls)
            assert not any(c.endswith("\\old") or c.endswith("/old") for c in scandir_calls)

    def test_step1_base_dir_text_changed_is_debounced_and_ignores_incomplete_unc(
        self, qapp: QApplication, tmp_path: Path
    ) -> None:
        view = LeaderWorkspaceView(base_dir=tmp_path)
        try:
            step1 = view.step1_widget
            view.state.step1_completed = True
            with patch("src.gui.leader_view.resolve_existing_machine_dir") as mock_res:
                step1.edit_base_dir.setText("")
                assert view.state.base_dir == tmp_path
                step1.edit_base_dir.setText(r"\\fstvn01")
                assert view.state.base_dir == tmp_path
                new_dir = tmp_path / "ws2"
                new_dir.mkdir()
                step1.edit_base_dir.setText(str(new_dir))
                # Immediate pure in-memory update, zero synchronous disk scan
                assert view.state.base_dir == new_dir
                assert view.state.step1_completed is False
                mock_res.assert_not_called()
        finally:
            view.close()

    def test_single_paste_reads_member_workbook_at_most_once(
        self, qapp: QApplication, tmp_path: Path
    ) -> None:
        app_dir = tmp_path / "app"
        app_dir.mkdir()
        ws = tmp_path / "workspace"
        m_dir = ws / "Virgo" / "1102YJ3NL0"
        m_dir.mkdir(parents=True)
        member_file = m_dir / "Son_mecha1.xlsx"
        wb = openpyxl.Workbook()
        ws_c = wb.active
        ws_c.title = "CTTT"
        ws_c["Q2"] = "OK"
        ws_c.cell(row=3, column=3, value="302YJ00100")
        ws_c.cell(row=3, column=5, value=2)
        wb.save(member_file)
        wb.close()

        view = LeaderWorkspaceView(base_dir=app_dir)
        try:
            step1 = view.step1_widget
            step1.machine_table.setRowCount(0)
            step1._add_machine_row(code="1102YJ3NL0", model_name="Virgo")

            real_load = openpyxl.load_workbook
            load_count = 0

            def counting_load(*args, **kwargs):
                nonlocal load_count
                load_count += 1
                return real_load(*args, **kwargs)

            with patch("openpyxl.load_workbook", side_effect=counting_load):
                step1.edit_base_dir.setText(str(ws))
                step1._on_base_dir_editing_finished()

            assert load_count == 1
            assert len(view.state.submissions) == 1
            assert view.state.submissions[0].is_submitted_ok is True
            assert len(view.state.consolidated_cttt) == 1
        finally:
            view.close()

    def test_generational_scan_controller_discards_stale_and_disposed_results(
        self, qapp: QApplication
    ) -> None:
        ctrl = GenerationalScanController()
        main_tid = threading.get_ident()
        worker_tids: list[int] = []
        delivered: list[str] = []
        release_gen1 = threading.Event()
        gen1_started = threading.Event()

        def slow_gen1() -> str:
            worker_tids.append(threading.get_ident())
            gen1_started.set()
            release_gen1.wait(timeout=2.0)
            return "stale-gen1"

        def fast_gen2() -> str:
            worker_tids.append(threading.get_ident())
            return "fresh-gen2"

        ctrl.submit(slow_gen1, on_result=delivered.append)
        assert gen1_started.wait(timeout=2.0)
        ctrl.submit(fast_gen2, on_result=delivered.append)
        release_gen1.set()
        assert ctrl.wait_for_idle(timeout_s=5.0)
        assert delivered == ["fresh-gen2"]
        assert all(tid != main_tid for tid in worker_tids)

        # After dispose, no callback is delivered
        delivered.clear()
        ctrl.dispose()
        ctrl.submit(lambda: "after-dispose", on_result=delivered.append)
        qapp.processEvents()
        assert delivered == []

    def test_async_scan_mode_populates_ui_across_views(
        self, qapp: QApplication, tmp_path: Path
    ) -> None:
        m_dir = tmp_path / "Virgo" / "1102YJ3NL0"
        m_dir.mkdir(parents=True)
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "CTTT"
        ws["Q2"] = "OK"
        ws.cell(row=3, column=3, value="P1")
        wb.save(m_dir / "Son_mecha1.xlsx")
        wb.save(m_dir / "PLM_1102YJ3NL0.xlsx")
        wb.save(m_dir / "R3_1102YJ3NL0.xlsx")
        wb.save(m_dir / "BOM_1102YJ3NL0.xlsx")
        wb.close()

        view = LeaderWorkspaceView(base_dir=tmp_path)
        try:
            view.step1_widget.machine_table.setRowCount(0)
            view.step1_widget._add_machine_row(code="1102YJ3NL0", model_name="Virgo")
            view.step1_widget.refresh_resume_banner(async_scan=True)
            assert view.step1_widget._resume_scan_ctrl.wait_for_idle(timeout_s=5.0)
            assert view.step1_widget._last_banner_summary is not None

            view.step2_widget.refresh_sourcing_table(async_scan=True)
            assert view.step2_widget._sourcing_scan_ctrl.wait_for_idle(timeout_s=5.0)
            assert view.step2_widget.sourcing_table.rowCount() == 1

            view.step3_widget.scan_submissions(async_scan=True)
            assert view.step3_widget._submission_scan_ctrl.wait_for_idle(timeout_s=5.0)
            assert view.step3_widget.submission_table.rowCount() == 1
        finally:
            view.close()

        rdlg = ResumeProjectDialog(base_dir=tmp_path)
        try:
            rdlg.refresh_project_list(async_scan=True)
            assert rdlg._scan_ctrl.wait_for_idle(timeout_s=5.0)
            assert any(p.get("machine_code") == "1102YJ3NL0" for p in rdlg.projects)
        finally:
            rdlg.close()

        bdlg = BOMUpdateDialog()
        try:
            bdlg._scan_folder(m_dir, allow_pickup=False, async_scan=True)
            assert bdlg._scan_ctrl.wait_for_idle(timeout_s=5.0)
            assert bdlg.current_bom_file == m_dir / "BOM_1102YJ3NL0.xlsx"
        finally:
            bdlg.close()

    def test_bom_update_dialog_safe_typing_single_browse_and_no_core7_mixing(
        self, qapp: QApplication, tmp_path: Path
    ) -> None:
        proto_dir = tmp_path / "T102YJ3NL0"
        proto_dir.mkdir()
        mp_outer_plm = tmp_path / "PLM_1102YJ3NL0.xlsx"
        proto_outer_plm = tmp_path / "PLM_T102YJ3NL0.xlsx"
        mp_outer_plm.write_bytes(b"mp_plm")
        proto_outer_plm.write_bytes(b"proto_plm")

        dlg = BOMUpdateDialog()
        try:
            # 1. Typing/pasting & editingFinished MUST NOT move/delete outer source files
            dlg.txt_folder.setText("")
            dlg.txt_folder.setText(r"\\fstvn01")
            dlg.txt_folder.setText(str(tmp_path))
            dlg._on_folder_editing_finished()
            assert mp_outer_plm.exists()
            assert proto_outer_plm.exists()

            # 2. Explicit pickup inside T102YJ3NL0 moves ONLY exact T102YJ3NL0, NEVER 1102YJ3NL0
            dlg._auto_pickup_outer_files(proto_dir)
            assert (proto_dir / "PLM_T102YJ3NL0.xlsx").exists()
            assert not proto_outer_plm.exists()
            assert mp_outer_plm.exists()
            assert not (proto_dir / "PLM_1102YJ3NL0.xlsx").exists()

            # 3. _browse_folder calls _scan_folder ONCE (not twice)
            with (
                patch("src.gui.bom_update_dialog.QFileDialog.getExistingDirectory", return_value=str(proto_dir)),
                patch.object(dlg, "_scan_folder") as mock_scan,
            ):
                dlg._browse_folder()
                assert mock_scan.call_count == 1
        finally:
            dlg.close()


# =============================================================================
# P0.2: Separation of app_install_dir vs workspace_root
# =============================================================================

class TestP02AppDirVsWorkspaceRoot:
    def test_templates_folder_not_misclassified_as_test_dir(
        self, monkeypatch: pytest.MonkeyPatch, tmp_path: Path
    ) -> None:
        monkeypatch.delenv("PYTEST_CURRENT_TEST", raising=False)
        templates_dir = tmp_path / "Templates"
        templates_dir.mkdir()
        mgr = MemberDatabaseManager(base_dir=templates_dir)
        assert mgr.is_test_dir is False

    def test_unc_base_dir_never_creates_sqlite_on_unc(self) -> None:
        mgr = get_member_database_manager(base_dir=r"\\nonexistent_server_xyz\Data\Project")
        assert mgr.base_dir == get_app_base_dir()
        assert not str(mgr.local_cache_path).startswith(r"\\")

    def test_step1_and_step4_settings_and_db_stay_under_app_install_dir(
        self, qapp: QApplication, tmp_path: Path
    ) -> None:
        app_dir = tmp_path / "app_install"
        ws_dir = tmp_path / "Templates_Workspace"
        app_dir.mkdir()
        ws_dir.mkdir()

        view = LeaderWorkspaceView(base_dir=app_dir)
        try:
            view.step1_widget.edit_base_dir.setText(str(ws_dir))
            assert view.step1_widget._get_settings_path() == app_dir / "config" / "settings.json"
            assert view.step4_widget._get_step4_settings_path() == app_dir / "config" / "settings.json"
            view.step1_widget._reload_roster_from_db()
            assert not (ws_dir / "data").exists()
            assert not (ws_dir / "config").exists()
        finally:
            view.close()

    def test_trigger_batch_and_consolidated_report_use_workspace_root_mode_a(
        self, qapp: QApplication, tmp_path: Path
    ) -> None:
        app_dir = tmp_path / "install"
        ws_dir = tmp_path / "workspace"
        m_dir = ws_dir / "110C103NL0"
        app_dir.mkdir()
        m_dir.mkdir(parents=True)
        plm = m_dir / "PLM_110C103NL0.xlsx"
        r3 = m_dir / "R3_110C103NL0.xlsx"
        wb = openpyxl.Workbook()
        wb.save(plm)
        wb.save(r3)
        wb.close()

        view = LeaderWorkspaceView(base_dir=app_dir)
        try:
            view.step1_widget.edit_base_dir.setText(str(ws_dir))
            view.state.machines = [
                MachineTarget(machine_code="110C103NL0", model_name="Virgo", folder_path=m_dir)
            ]
            captured: dict[str, object] = {}

            class _FakeThread:
                def __init__(self):
                    self.started = MagicMock()
                    self.finished = MagicMock()

                def isRunning(self):
                    return False

                def start(self):
                    pass

                def deleteLater(self):
                    pass

            def fake_worker(**kwargs):
                captured.update(kwargs)
                w = MagicMock()
                return w

            with (
                patch("src.gui.leader_view.QThread", _FakeThread),
                patch("src.gui.leader_view.BatchReconciliationWorker", side_effect=fake_worker),
            ):
                view.trigger_batch_reconciliation()

            assert captured["plm_path"] == plm
            assert captured["r3_path"] == r3

            with patch.object(QMessageBox, "information"):
                rep = view.trigger_consolidated_report()
            assert rep is not None
            assert str(rep).startswith(str(ws_dir))
            assert not (app_dir / "Virgo" / "Reports").exists()
        finally:
            view.close()


# =============================================================================
# P0.3: .xlsm Integrity, Atomic Writes & Data-Loss Prevention
# =============================================================================

class TestP03XlsmAndRouterSafety:
    def test_member_submit_and_unlock_preserve_vba_clear_stale_rows_and_skip_lock(
        self, qapp: QApplication, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        monkeypatch.setattr(QMessageBox, "information", lambda *a, **kw: None)
        monkeypatch.setattr(QMessageBox, "warning", lambda *a, **kw: QMessageBox.StandardButton.Yes)

        mach_dir = tmp_path / "1102YJ3NL0"
        mach_dir.mkdir()
        # Create Excel lock file that alphabetically sorts before Son_mecha1.xlsm
        (mach_dir / "~$Son_mecha1.xlsm").write_bytes(b"lock")
        xlsm = mach_dir / "Son_mecha1.xlsm"
        _make_xlsm_with_vba(xlsm, with_q2_ok=False)

        mv = MemberWorkspaceView(base_dir=tmp_path)
        try:
            assert mv.load_machine_directory(mach_dir) is True
            assert mv.current_assignment_file == xlsm

            # Shrink MSI and Label tables to 1 row so stale row 3 MUST be cleared on resubmit
            mv.msi_table.setRowCount(1)
            mv.msi_table.setItem(0, 0, QTableWidgetItem("NEW_BC_1"))
            mv.label_table.setRowCount(1)
            mv.label_table.setItem(0, 2, QTableWidgetItem("NEW_LBL_1"))

            saved = mv.submit_data()
            assert saved == xlsm

            # No leftover .tmp files
            assert not list(mach_dir.glob("*.tmp*"))

            # VBA bin & macroEnabled ContentType preserved
            with zipfile.ZipFile(xlsm, "r") as zf:
                assert "xl/vbaProject.bin" in zf.namelist()
                ct = zf.read("[Content_Types].xml")
                assert b"macroEnabled.main+xml" in ct
                assert b"spreadsheetml.sheet.main+xml" not in ct

            wb = openpyxl.load_workbook(xlsm, data_only=True)
            try:
                assert wb["CTTT"]["Q2"].value == "OK"
                assert wb["MSI"].cell(row=2, column=1).value == "NEW_BC_1"
                assert wb["MSI"].cell(row=3, column=1).value is None
                assert wb["Label_7980_7990"].cell(row=2, column=3).value == "NEW_LBL_1"
                assert wb["Label_7980_7990"].cell(row=3, column=3).value is None
            finally:
                wb.close()

            # Unlock also preserves VBA & macroEnabled ContentType
            mv.unlock_submission()
            with zipfile.ZipFile(xlsm, "r") as zf:
                assert "xl/vbaProject.bin" in zf.namelist()
                assert b"macroEnabled.main+xml" in zf.read("[Content_Types].xml")
            wb2 = openpyxl.load_workbook(xlsm, data_only=True)
            try:
                assert wb2["CTTT"]["Q2"].value is None
            finally:
                wb2.close()
        finally:
            mv.close()

    def test_pcd_plan_dialog_never_overwrites_existing_xlsm_and_validates_fallback(
        self, qapp: QApplication, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        from src.core.member_database import MemberRecord

        monkeypatch.setattr(QMessageBox, "information", lambda *a, **kw: None)
        monkeypatch.setattr(QMessageBox, "question", lambda *a, **kw: QMessageBox.StandardButton.Yes)
        # Force fallback empty workbook creation (missing template)
        monkeypatch.setattr("src.gui.pcd_plan_dialog.DEFAULT_MEMBER_TEMPLATE", str(tmp_path / "missing_tpl.xlsm"))

        mgr = MemberDatabaseManager(base_dir=tmp_path / "app", remote_db_path=tmp_path / "master.db")
        mgr.add_member(MemberRecord(account_id="EngKeep", full_name="Keep", department="Cơ 1", machine_names="Virgo"))
        mgr.add_member(MemberRecord(account_id="EngNew", full_name="New", department="Cơ 1", machine_names="Virgo"))

        target_dir = tmp_path / "Virgo" / "MP" / "2026.12" / "1102YJ3NL0"
        target_dir.mkdir(parents=True)
        existing_file = target_dir / "EngKeep.xlsm"
        sentinel = b"EXISTING_ENGINEER_WORK_DO_NOT_OVERWRITE"
        existing_file.write_bytes(sentinel)

        from PyQt6.QtWidgets import QCheckBox, QHBoxLayout, QWidget
        from src.services.pcd_plan_service import PCDPlanService

        mock_plan_svc = MagicMock(spec=PCDPlanService)
        mock_plan_svc.base_dir = tmp_path
        mock_plan_svc.find_monthly_plan_file.return_value = None
        monkeypatch.setattr(QMessageBox, "warning", lambda *a, **kw: None)
        monkeypatch.setattr(QMessageBox, "critical", lambda *a, **kw: None)

        dlg = PCDPlanScanDialog(plan_service=mock_plan_svc, db_manager=mgr)
        try:
            dlg.chk_send_email.setChecked(False)
            dlg.table.setRowCount(1)
            chk_host = QWidget()
            chk_lay = QHBoxLayout(chk_host)
            chk_box = QCheckBox()
            chk_box.setChecked(True)
            chk_lay.addWidget(chk_box)
            dlg.table.setCellWidget(0, 0, chk_host)
            dlg.table.setItem(0, 1, QTableWidgetItem("1102YJ3NL0"))
            dlg.table.setItem(0, 4, QTableWidgetItem("Virgo"))
            dlg.table.setItem(0, 6, QTableWidgetItem(str(target_dir)))

            created: list[Path] = []
            dlg.projects_created.connect(created.extend)
            dlg._on_execute_clicked()

            assert target_dir in created
            assert existing_file.read_bytes() == sentinel
            new_file = target_dir / "EngNew.xlsm"
            assert new_file.exists()
            with zipfile.ZipFile(new_file, "r") as zf:
                ct = zf.read("[Content_Types].xml")
                assert b"macroEnabled.main+xml" in ct
                assert b"spreadsheetml.sheet.main+xml" not in ct
            assert not list(target_dir.glob("*.tmp*"))
        finally:
            dlg.close()

    def test_bom_workspace_router_preserves_dest_and_cleans_tmp_on_replace_failure(
        self, tmp_path: Path
    ) -> None:
        m_dir = tmp_path / "1102YJ3NL0"
        m_dir.mkdir()
        dest = m_dir / "PLM_1102YJ3NL0.xlsx"
        dest.write_bytes(b"ORIGINAL_DEST_CONTENT")
        src = tmp_path / "PLM_1102YJ3NL0.xlsx"
        src.write_bytes(b"NEW_SRC_CONTENT_DIFFERENT_SIZE")

        router = BOMWorkspaceRouter(max_depth=2)
        orig_replace = Path.replace

        def failing_replace(self_p: Path, target_p: Path):
            if ".~routing_" in self_p.name:
                raise PermissionError("simulated AV/SMB lock")
            return orig_replace(self_p, target_p)

        with (
            patch.object(router, "_archive_old_file", return_value=None),
            patch.object(Path, "replace", failing_replace),
        ):
            action = router.route_file(
                source_file=src,
                known_machine_dirs={"1102YJ3NL0": m_dir},
                workspace_roots=[tmp_path],
                remove_outer_source=True,
                explicit_part_code="1102YJ3NL0",
            )

        assert action.status == "error"
        assert dest.exists()
        assert dest.read_bytes() == b"ORIGINAL_DEST_CONTENT"
        assert not list(m_dir.glob(".~routing_*.tmp"))

    def test_bom_workspace_router_unmocked_archive_preserves_dest_on_replace_failure(
        self, tmp_path: Path
    ) -> None:
        m_dir = tmp_path / "1102YJ3NL0"
        m_dir.mkdir()
        dest = m_dir / "PLM_1102YJ3NL0.xlsx"
        dest.write_bytes(b"ORIGINAL_DEST_CONTENT")
        src = tmp_path / "PLM_1102YJ3NL0.xlsx"
        src.write_bytes(b"NEW_SRC_CONTENT_DIFFERENT_SIZE")

        router = BOMWorkspaceRouter(max_depth=2)
        orig_replace = Path.replace

        def failing_replace(self_p: Path, target_p: Path):
            if ".~routing_" in self_p.name:
                raise PermissionError("simulated AV/SMB lock")
            return orig_replace(self_p, target_p)

        # Do NOT mock _archive_old_file: active dest must still survive replace() failure.
        with patch.object(Path, "replace", failing_replace):
            action = router.route_file(
                source_file=src,
                known_machine_dirs={"1102YJ3NL0": m_dir},
                workspace_roots=[tmp_path],
                remove_outer_source=True,
                explicit_part_code="1102YJ3NL0",
            )

        assert action.status == "error"
        assert dest.exists()
        assert dest.read_bytes() == b"ORIGINAL_DEST_CONTENT"
        assert src.exists()
        assert not list(m_dir.glob(".~routing_*.tmp"))

    def test_member_submit_preserves_template_formulas_skips_merged_and_tmp_files(
        self, qapp: QApplication, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        import shutil

        monkeypatch.setattr(QMessageBox, "information", lambda *a, **kw: None)
        monkeypatch.setattr(QMessageBox, "warning", lambda *a, **kw: QMessageBox.StandardButton.Yes)

        # 1. Real formnguoidung.xlsm keeps trailing VLOOKUP/IF formulas & VBA intact
        tpl = Path("formnguoidung.xlsm")
        assert tpl.exists()
        mach_dir = tmp_path / "1102YJ3NL0"
        mach_dir.mkdir()
        (mach_dir / ".~Son_mecha1_999.tmp.xlsm").write_bytes(b"staging")
        xlsm = mach_dir / "Son_mecha1.xlsm"
        shutil.copy2(tpl, xlsm)

        mv = MemberWorkspaceView(base_dir=tmp_path)
        try:
            assert mv.load_machine_directory(mach_dir) is True
            assert mv.current_assignment_file == xlsm
            mv.add_cttt_row(page="01", part_code="302YJ00100", part_name="Bracket", quantity=1.0)
            assert mv.submit_data() == xlsm

            wb_chk = openpyxl.load_workbook(xlsm, data_only=False)
            try:
                formula_r4_g = wb_chk["CTTT"].cell(row=4, column=7).value
                assert isinstance(formula_r4_g, str) and formula_r4_g.startswith("=VLOOKUP(")
            finally:
                wb_chk.close()
            with zipfile.ZipFile(xlsm, "r") as zf:
                assert zf.testzip() is None
                assert "xl/vbaProject.bin" in zf.namelist()
        finally:
            mv.close()

        # 2. MergedCell in trailing CTTT rows does not crash submit_data()
        merged_file = tmp_path / "MergedMember.xlsx"
        wb_m = openpyxl.Workbook()
        ws_m = wb_m.active
        ws_m.title = "CTTT"
        ws_m.append(["H"] * 17)
        ws_m.append(["H"] * 17)
        ws_m.cell(row=3, column=3, value="P100")
        ws_m.merge_cells("A5:B5")
        wb_m.save(merged_file)
        wb_m.close()

        mv2 = MemberWorkspaceView(base_dir=tmp_path)
        try:
            mv2.open_assignment_package(merged_file)
            assert mv2.submit_data() == merged_file
        finally:
            mv2.close()


# =============================================================================
# P0.4: Theme / Retranslate Storm Prevention & Dialog Unsubscription
# =============================================================================

class TestP04NoStormsAndDialogCleanup:
    def test_theme_and_language_switch_trigger_zero_smb_scans_or_plant_override(
        self, qapp: QApplication, tmp_path: Path
    ) -> None:
        i18n = get_i18n()
        orig_lang = i18n.current_language
        view = LeaderWorkspaceView(base_dir=tmp_path)
        plm_dlg = PLMDownloadDialog(default_dir=tmp_path, config_path=tmp_path / "cfg.json")
        scan_dlg = BOMScanDialog(dest_dir=tmp_path, config_path=tmp_path / "cfg.json")
        try:
            plm_dlg.edit_sap_plant.setText("2200")
            with (
                patch.object(view.step1_widget, "refresh_resume_banner") as m_s1,
                patch.object(view.step2_widget, "refresh_sourcing_table") as m_s2,
                patch.object(view.step3_widget, "scan_submissions") as m_s3,
                patch.object(view.step4_widget, "refresh_kanban_board") as m_s4,
                patch("src.gui.leader_view.inspect_machine_project_dir") as m_insp,
                patch("src.gui.plm_download_dialog.scan_bom_directory") as m_scan,
                patch("openpyxl.load_workbook") as m_wb,
            ):
                view.on_theme_changed("dark")
                view.on_theme_changed("light")
                i18n.set_language("zh")
                assert plm_dlg.edit_sap_plant.text() == "2200"
                plm_dlg.edit_sap_plant.setText("2100")
                i18n.set_language("vi")
                assert plm_dlg.edit_sap_plant.text() == "2100"

                m_s1.assert_not_called()
                m_s2.assert_not_called()
                m_s3.assert_not_called()
                m_s4.assert_not_called()
                m_insp.assert_not_called()
                m_scan.assert_not_called()
                m_wb.assert_not_called()
        finally:
            plm_dlg.close()
            scan_dlg.close()
            view.close()
            i18n.set_language(orig_lang)

    def test_modal_dialogs_unsubscribe_i18n_and_theme_on_done(
        self, qapp: QApplication, tmp_path: Path
    ) -> None:
        from src.gui.member_roster_dialog import MemberRosterDialog
        from src.gui.settings_dialog import SettingsDialog

        from src.services.pcd_plan_service import PCDPlanService

        mock_plan_svc = MagicMock(spec=PCDPlanService)
        mock_plan_svc.base_dir = tmp_path
        mock_plan_svc.find_monthly_plan_file.return_value = None
        i18n = get_i18n()
        dialogs = [
            BOMUpdateDialog(),
            PCDPlanScanDialog(plan_service=mock_plan_svc, db_manager=MemberDatabaseManager(base_dir=tmp_path)),
            PLMDownloadDialog(default_dir=tmp_path, config_path=tmp_path / "cfg.json"),
            BOMScanDialog(dest_dir=tmp_path, config_path=tmp_path / "cfg.json"),
            MemberRosterDialog(base_dir=tmp_path),
            SettingsDialog(config_path=tmp_path / "settings.json"),
        ]
        for dlg in dialogs:
            dlg.reject()
            # Ensure bound retranslate_ui is no longer registered
            assert dlg.retranslate_ui not in i18n._listeners
            # Verify post-exec Python attribute access still works cleanly (not deleted prematurely)
            if isinstance(dlg, PLMDownloadDialog):
                assert dlg.dest_dir is not None
            dlg.deleteLater()
        dialogs.clear()
        qapp.processEvents()


class TestP0ReviewHardening:
    def test_normalize_cross_factory_unc_handles_quotes_and_extra_slashes(self) -> None:
        from src.core.path_utils import normalize_cross_factory_unc_path

        assert normalize_cross_factory_unc_path(r"\\fstvn01\Data\foo") == r"\\fstvn01.kdtvn.local\Data\foo"
        assert normalize_cross_factory_unc_path('"\\\\fstvn01\\Data\\foo"') == r"\\fstvn01.kdtvn.local\Data\foo"
        assert normalize_cross_factory_unc_path(r"\\\fstvn01\Data\foo") == r"\\fstvn01.kdtvn.local\Data\foo"

    def test_async_scan_is_busy_survives_stale_queued_delivery(self, qapp: QApplication) -> None:
        ctrl = GenerationalScanController()
        try:
            ctrl.submit(lambda: "g1", on_result=lambda _x: None)
            time.sleep(0.08)
            gate = threading.Event()
            ctrl.submit(lambda: (gate.wait(2.0), "g2")[1], on_result=lambda _x: None)
            gate.set()
            deadline = time.monotonic() + 2.0
            while ctrl._active_count > 0 and time.monotonic() < deadline:
                time.sleep(0.01)
            # Simulate stale gen-1 queued delivery arriving before gen-2 delivery
            ctrl._on_finished(1, "g1")
            assert ctrl.is_busy is True
            assert ctrl.wait_for_idle(timeout_s=5.0)
            assert ctrl.is_busy is False
        finally:
            ctrl.dispose()

    def test_workbook_cache_not_poisoned_by_transient_lock_and_shares_legacy_mode(
        self, tmp_path: Path
    ) -> None:
        from src.gui.leader_view import _clear_member_workbook_cache, _inspect_member_workbook_cached

        _clear_member_workbook_cache()
        f = tmp_path / "Son_mecha1.xlsx"
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "CTTT"
        ws["Q2"] = "OK"
        ws.cell(row=3, column=3, value="302YJ00100")
        wb.save(f)
        wb.close()

        with patch("openpyxl.load_workbook", side_effect=PermissionError("transient Excel lock")):
            assert _inspect_member_workbook_cached(f)[0] is False

        real_load = openpyxl.load_workbook
        loads = 0

        def counting_load(*args, **kwargs):
            nonlocal loads
            loads += 1
            return real_load(*args, **kwargs)

        with patch("openpyxl.load_workbook", side_effect=counting_load):
            res_legacy = _inspect_member_workbook_cached(f, is_legacy_unit=True)
            res_std = _inspect_member_workbook_cached(f, is_legacy_unit=False)
        assert res_legacy[0] is True
        assert res_std[0] is True
        assert loads == 1

    def test_execute_consolidation_sync_outside_pytest_and_resume_async_select(
        self, qapp: QApplication, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        m_dir = tmp_path / "Virgo" / "1102YJ3NL0"
        m_dir.mkdir(parents=True)
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "CTTT"
        ws["Q2"] = "OK"
        ws.cell(row=3, column=3, value="302YJ00100")
        ws.cell(row=3, column=5, value=2)
        wb.save(m_dir / "Son_mecha1.xlsx")
        wb.close()

        monkeypatch.setattr(QMessageBox, "warning", lambda *a, **kw: None)
        monkeypatch.setattr(QMessageBox, "information", lambda *a, **kw: None)
        view = LeaderWorkspaceView(base_dir=tmp_path)
        try:
            view.step1_widget.machine_table.setRowCount(0)
            view.step1_widget._add_machine_row(code="1102YJ3NL0", model_name="Virgo")
            view.step1_widget.sync_state_from_ui()
            monkeypatch.delenv("PYTEST_CURRENT_TEST", raising=False)
            assert view.step3_widget.execute_consolidation(silent=True) is True
            assert view.state.step3_completed is True
            assert len(view.state.consolidated_cttt) == 1
        finally:
            view.close()

        # ResumeProjectDialog selects target code once async scan finishes
        m_dir2 = tmp_path / "Virgo" / "1109ZZ9NL0"
        m_dir2.mkdir(parents=True)
        (m_dir2 / "PLM_1109ZZ9NL0.xlsx").write_bytes(b"x")
        rdlg = ResumeProjectDialog(base_dir=tmp_path)
        try:
            rdlg.refresh_project_list(async_scan=True, select_code="1109ZZ9NL0")
            assert rdlg._scan_ctrl.wait_for_idle(timeout_s=5.0)
            sel = rdlg._get_selected_project_rows()
            assert sel and rdlg._visible_projects[sel[0]].get("machine_code") == "1109ZZ9NL0"
        finally:
            rdlg.close()

    def test_async_mixed_hit_miss_paste_performs_zero_main_thread_scandir(
        self, qapp: QApplication, tmp_path: Path
    ) -> None:
        ws_dir = tmp_path / "ws"
        for mod in ("Virgo", "Leo", "Spica"):
            (ws_dir / mod / "MP" / "2026.11").mkdir(parents=True)
        hit = ws_dir / "Virgo" / "MP" / "2026.11" / "1102YJ3NL0"
        hit.mkdir(parents=True)
        (hit / "PLM_1102YJ3NL0.xlsx").write_bytes(b"x")

        view = LeaderWorkspaceView(base_dir=tmp_path / "app")
        try:
            view.step1_widget.machine_table.setRowCount(0)
            view.step1_widget._add_machine_row(code="1102YJ3NL0", model_name="Virgo")
            view.step1_widget._add_machine_row(code="110MISS999", model_name="Spica")
            view.step1_widget.edit_base_dir.setText(str(ws_dir))

            main_tid = threading.get_ident()
            main_scandirs: list[str] = []
            real_scandir = os.scandir

            def spy_scandir(p="."):
                if threading.get_ident() == main_tid and str(ws_dir).lower() in str(p).lower():
                    main_scandirs.append(str(p))
                return real_scandir(p)

            with patch("os.scandir", side_effect=spy_scandir):
                view.step1_widget.refresh_resume_banner(async_scan=True)
                assert view.step1_widget._resume_scan_ctrl.wait_for_idle(timeout_s=5.0)
            assert main_scandirs == []
        finally:
            view.close()

    def test_step4_auto_pickup_exact_match_and_offline_unc_guards(
        self, qapp: QApplication, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        from PyQt6.QtWidgets import QCheckBox, QHBoxLayout, QWidget
        from src.services.pcd_plan_service import PCDPlanService

        clear_unc_host_cache()
        proto_dir = tmp_path / "Virgo" / "T102YJ3NL0"
        proto_dir.mkdir(parents=True)
        mp_outer = tmp_path / "Virgo" / "PLM_1102YJ3NL0.xlsx"
        mp_outer.write_bytes(b"mp_only")

        view = LeaderWorkspaceView(base_dir=tmp_path)
        try:
            view.state.machines = [
                MachineTarget(machine_code="T102YJ3NL0", model_name="Virgo", folder_path=proto_dir)
            ]
            view.step4_widget._auto_pickup_outer_bom_files()
            assert mp_outer.exists()
            assert not (proto_dir / "PLM_1102YJ3NL0.xlsx").exists()

            # Offline UNC in trigger_consolidated_report returns None cleanly with zero raw is_dir/mkdir
            view.step1_widget.edit_base_dir.setText(r"\\offline_guard_host\share\ws")
            raw_ops: list[str] = []
            orig_isdir = Path.is_dir
            orig_exists = Path.exists

            def spy_isdir(sp: Path) -> bool:
                if "offline_guard_host" in str(sp):
                    raw_ops.append(f"is_dir:{sp}")
                    return False
                return orig_isdir(sp)

            def spy_exists(sp: Path) -> bool:
                if "offline_guard_host" in str(sp):
                    raw_ops.append(f"exists:{sp}")
                    return False
                return orig_exists(sp)

            monkeypatch.setattr(QMessageBox, "critical", lambda *a, **kw: None)
            monkeypatch.setattr(QMessageBox, "information", lambda *a, **kw: None)
            monkeypatch.setattr(QMessageBox, "warning", lambda *a, **kw: None)
            with (
                patch("socket.create_connection", side_effect=OSError("offline")),
                patch.object(Path, "is_dir", spy_isdir),
                patch.object(Path, "exists", spy_exists),
            ):
                assert view.trigger_consolidated_report() is None
                # Also verify PCDPlanScanDialog skips raw Path.exists() on offline UNC
                svc = MagicMock(spec=PCDPlanService)
                svc.base_dir = tmp_path
                svc.find_monthly_plan_file.return_value = None
                mgr = MemberDatabaseManager(base_dir=tmp_path / "app_db", remote_db_path=tmp_path / "m.db")
                pdlg = PCDPlanScanDialog(plan_service=svc, db_manager=mgr)
                try:
                    pdlg.chk_send_email.setChecked(False)
                    pdlg.table.setRowCount(1)
                    host = QWidget()
                    lay = QHBoxLayout(host)
                    chk = QCheckBox()
                    chk.setChecked(True)
                    lay.addWidget(chk)
                    pdlg.table.setCellWidget(0, 0, host)
                    pdlg.table.setItem(0, 1, QTableWidgetItem("1102YJ3NL0"))
                    pdlg.table.setItem(0, 4, QTableWidgetItem("Virgo"))
                    pdlg.table.setItem(0, 6, QTableWidgetItem(r"\\offline_guard_host\share\Virgo\1102YJ3NL0"))
                    pdlg._on_execute_clicked()
                finally:
                    pdlg.close()
                    assert QApplication.overrideCursor() is None
            assert raw_ops == []
        finally:
            view.close()
