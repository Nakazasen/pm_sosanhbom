"""Comprehensive unit tests for Round 2 (P1) Single-Source-of-Truth & Download UX.

Covers:
- P1.1: Unified paths.base_dir across SettingsDialog <-> Step 1 <-> PLMDownloadDialog,
        auto-persistence (without polluting repo config/settings.json), startup restore,
        offline-safe normalized _get_default_leader_base_dir(), and SettingsDialog sync in app.py.
- P1.2: 2 destination radio modes, get_persisted_download_dir() offline UNC guard + fallback
        chain (per-model -> last_download_dir -> default), _user_overrode_dest protection,
        smart suggestion banner refresh on dest/radio changes, async Destination Preview table
        (with AGENTS.md §1 sort indicator -1), full path of backup_before_<model>_filter,
        and cached backup reuse notice.
- P1.3: Auto-prefill txt_parts from Step 1 active project_parts (editable) and multi-model
        unmatched (Rule A2) fallback into <dest_root>/<Model>/ (including standalone SecondSource,
        no double-nesting, single-model flat retention, and unknown-part flat retention).
- P1.4: Lightweight sync_state_from_ui() skipping is_excluded=True rows before opening
        PLMDownloadDialog, model_name + use_cache=True in _route_downloaded_file(),
        single _auto_route_model_files_to_machine_dirs() call with dlg.dest_dir read before
        deleteLater(), leaf-only is_canonical_so_sanh_root(), _resolve_download_default_dir(),
        unified _BOM suffix in resume_project_from_info(), async BOMScanDialog (not mixing
        extra_roots on custom browse), async loose-file sync, guarded UNC mkdir/SO_SANH check,
        full _set_ui_busy(True) lock, preserved custom dates in _populate_date_table(),
        async _send_diagnostic_log_manual(), and trilingual retranslate_ui() parity.
"""

from __future__ import annotations

from datetime import date
import json
import os
from pathlib import Path
import threading
import time
from unittest.mock import MagicMock, patch

import pytest

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from PyQt6.QtCore import QDate, Qt
from PyQt6.QtWidgets import QApplication, QDateEdit, QDialog, QMessageBox

from src.automation.tc2412.second_source import (
    PreparedSecondSourceBOM,
    ResolvedSecondSourceUnit,
)
from src.core.path_utils import (
    CANONICAL_SO_SANH_BASE_DIR_UNC,
    clear_unc_host_cache,
    get_default_settings_path,
    get_persisted_workspace_base_dir,
    is_canonical_so_sanh_root,
    normalize_cross_factory_unc_path,
    save_persisted_workspace_base_dir,
)
from src.gui.app import SSBOMMainWindow
from src.gui.leader_view import (
    LeaderWorkspaceView,
    MachineTarget,
    _get_default_leader_base_dir,
    _resolve_download_default_dir,
)
from src.gui.plm_download_dialog import (
    BOMDownloadItem,
    BOMScanDialog,
    MODE_PLM,
    MODE_SAP,
    PLMDownloadDialog,
    UnifiedBOMDownloadWorker,
    compute_destination_preview_and_backups,
    get_persisted_download_dir,
    is_multi_model_batch,
    resolve_unmatched_fallback_dir,
    scan_bom_directory,
)
from src.gui.settings_dialog import SettingsDialog
from src.services.bom_workspace_router import BOMWorkspaceRouter
from src.ui.i18n import get_i18n


_QAPP_REF: QApplication | None = None


@pytest.fixture(scope="module")
def qapp() -> QApplication:
    global _QAPP_REF
    app = QApplication.instance()
    if app is None:
        app = QApplication([])
    _QAPP_REF = app
    yield app
    app.processEvents()


# =============================================================================
# P1.1 — Single Source of Truth for paths.base_dir
# =============================================================================


class TestP11BaseDirSingleSourceOfTruth:
    def test_default_leader_base_dir_normalized_without_network_probe(self) -> None:
        clear_unc_host_cache()
        with patch("socket.create_connection") as m_sock:
            default_dir = _get_default_leader_base_dir()
            m_sock.assert_not_called()
        assert str(default_dir) == normalize_cross_factory_unc_path(CANONICAL_SO_SANH_BASE_DIR_UNC)
        assert str(default_dir).lower().startswith("\\\\fstvn01.kdtvn.local\\data\\")

    def test_save_base_dir_refuses_tracked_repo_settings_in_pytest(self, tmp_path: Path) -> None:
        repo_cfg = Path(__file__).resolve().parents[2] / "config" / "settings.json"
        before = repo_cfg.read_text(encoding="utf-8")
        ok = save_persisted_workspace_base_dir(tmp_path, config_path=repo_cfg)
        assert ok is False
        assert repo_cfg.read_text(encoding="utf-8") == before

    def test_step1_auto_persists_and_restores_on_startup(self, qapp: QApplication, tmp_path: Path) -> None:
        cfg_file = tmp_path / "runtime_settings.json"
        cfg_file.write_text(json.dumps({"theme": "dark", "paths": {"last_download_dir": "X"}}), encoding="utf-8")
        ws_dir = tmp_path / "Project_LEO"
        ws_dir.mkdir()

        clear_unc_host_cache()
        with patch("socket.create_connection", side_effect=OSError("offline in unit test")):
            view1 = LeaderWorkspaceView(base_dir=None, config_path=cfg_file, app_install_dir=tmp_path)
            try:
                # Missing paths.base_dir -> falls back to normalized canonical UNC without blocking
                assert view1.state.base_dir == _get_default_leader_base_dir()
                # Edit base_dir in Step 1 and commit
                view1.step1_widget.edit_base_dir.setText(str(ws_dir))
                view1.step1_widget._on_base_dir_editing_finished()
            finally:
                view1.close()
                view1.deleteLater()
                qapp.processEvents()

        saved = json.loads(cfg_file.read_text(encoding="utf-8"))
        assert saved["theme"] == "dark"
        assert saved["paths"]["last_download_dir"] == "X"
        assert saved["paths"]["base_dir"] == str(ws_dir)

        # Re-open app with same config_path -> restores persisted paths.base_dir
        view2 = LeaderWorkspaceView(base_dir=None, config_path=cfg_file, app_install_dir=tmp_path)
        try:
            assert view2.state.base_dir == ws_dir
            assert view2.step1_widget.edit_base_dir.text() == str(ws_dir)
        finally:
            view2.close()
            view2.deleteLater()
            qapp.processEvents()

    def test_persisted_short_unc_normalized_without_blocking(self, tmp_path: Path) -> None:
        cfg_file = tmp_path / "settings.json"
        cfg_file.write_text(
            json.dumps({"paths": {"base_dir": r"\\fstvn01\Data\Share\LEO\DMT_BOM"}}),
            encoding="utf-8",
        )
        with patch("socket.create_connection") as m_sock:
            loaded = get_persisted_workspace_base_dir(config_path=cfg_file)
            m_sock.assert_not_called()
        assert str(loaded) == r"\\fstvn01.kdtvn.local\Data\Share\LEO\DMT_BOM"

    def test_settings_dialog_syncs_base_dir_back_to_leader_view(
        self, qapp: QApplication, tmp_path: Path
    ) -> None:
        cfg_file = tmp_path / "settings.json"
        ws1 = tmp_path / "ws_initial"
        ws2 = tmp_path / "ws_updated_from_settings"
        ws1.mkdir()
        ws2.mkdir()
        cfg_file.write_text(json.dumps({"paths": {"base_dir": str(ws1)}}), encoding="utf-8")

        win = SSBOMMainWindow(base_dir=None, config_path=cfg_file)
        try:
            assert win.leader_view.state.base_dir == ws1

            def _fake_exec(dlg_self: SettingsDialog) -> int:
                dlg_self.base_dir_edit.setText(str(ws2))
                dlg_self.save_and_close()
                return QDialog.DialogCode.Accepted

            with patch.object(SettingsDialog, "exec", _fake_exec):
                win.open_settings_dialog()

            assert win.leader_view.state.base_dir == ws2
            assert win.leader_view.step1_widget.edit_base_dir.text() == str(ws2)
        finally:
            win.close()
            win.deleteLater()
            qapp.processEvents()

    def test_standalone_plm_dialog_project_radio_uses_persisted_base_dir(
        self, qapp: QApplication, tmp_path: Path
    ) -> None:
        cfg_file = tmp_path / "settings.json"
        proj_dir = tmp_path / "PersistedProject"
        custom_dir = tmp_path / "StandaloneDL"
        proj_dir.mkdir()
        custom_dir.mkdir()
        cfg_file.write_text(
            json.dumps({"paths": {"base_dir": str(proj_dir), "last_download_dir": str(custom_dir)}}),
            encoding="utf-8",
        )
        dlg = PLMDownloadDialog(default_dir=None, config_path=cfg_file)
        try:
            assert dlg.rb_dest_custom.isChecked() is True
            assert dlg.dest_dir == custom_dir
            dlg.rb_dest_project.setChecked(True)
            assert dlg.dest_dir == proj_dir
            assert dlg.edit_dest.isReadOnly() is True
        finally:
            dlg.close()
            dlg.deleteLater()
            qapp.processEvents()


# =============================================================================
# P1.2 — Destination Radio UX, Offline UNC Guard, Banner, Preview, Backup Cache
# =============================================================================


class TestP12DownloadDestinationUX:
    def test_get_persisted_download_dir_guards_offline_unc_and_falls_back(self, tmp_path: Path) -> None:
        clear_unc_host_cache()
        cfg_file = tmp_path / "settings.json"
        valid_global = tmp_path / "GlobalValid"
        valid_global.mkdir()
        cfg_file.write_text(
            json.dumps({
                "paths": {
                    "last_download_dirs_by_model": {"Virgo": r"\\offline_p1_host\share\Virgo"},
                    "last_download_dir": str(valid_global),
                }
            }),
            encoding="utf-8",
        )
        with patch("socket.create_connection", side_effect=OSError("offline")):
            resolved = get_persisted_download_dir("Virgo", fallback_dir=tmp_path / "fb", config_path=cfg_file)
        assert resolved == valid_global

        # When both per-model and global are offline/incomplete UNC -> returns fallback cleanly
        cfg_file.write_text(
            json.dumps({
                "paths": {
                    "last_download_dirs_by_model": {"Virgo": r"\\fstvn01"},
                    "last_download_dir": r"\\offline_p1_host\share\global",
                }
            }),
            encoding="utf-8",
        )
        fb = tmp_path / "FallbackDir"
        with patch("socket.create_connection", side_effect=OSError("offline")):
            resolved2 = get_persisted_download_dir("Virgo", fallback_dir=fb, config_path=cfg_file)
        assert resolved2 == fb

    def test_user_overrode_dest_prevents_silent_overwrite_on_text_and_model_change(
        self, qapp: QApplication, tmp_path: Path
    ) -> None:
        cfg_file = tmp_path / "settings.json"
        proj_dir = tmp_path / "Proj"
        manual_dir = tmp_path / "ManualChoice"
        virgo_stale = tmp_path / "StaleVirgo"
        libra_stale = tmp_path / "StaleLibra"
        for d in (proj_dir, manual_dir, virgo_stale, libra_stale):
            d.mkdir()
        cfg_file.write_text(
            json.dumps({
                "paths": {
                    "last_download_dirs_by_model": {
                        "Virgo": str(virgo_stale),
                        "Libra235ppm": str(libra_stale),
                    },
                    "last_download_dir": str(virgo_stale),
                }
            }),
            encoding="utf-8",
        )
        dlg = PLMDownloadDialog(default_dir=proj_dir, initial_model="Virgo", config_path=cfg_file)
        try:
            dlg.rb_dest_custom.setChecked(True)
            # Even BEFORE manual browse, pasting a part code MUST NOT silently overwrite dest_dir
            before_paste = dlg.dest_dir
            dlg.txt_parts.setPlainText("110C3F3NL0")  # Libra235ppm
            assert dlg.dest_dir == before_paste

            # Browse to manual_dir -> sets _user_overrode_dest=True
            with patch("PyQt6.QtWidgets.QFileDialog.getExistingDirectory", return_value=str(manual_dir)):
                dlg._browse_dest_dir()
            assert dlg._user_overrode_dest is True
            assert dlg.dest_dir == manual_dir

            # Switching model combo and pasting different models MUST keep manual_dir
            idx = dlg.combo_model.findText("Virgo")
            if idx >= 0:
                dlg.combo_model.setCurrentIndex(idx)
            assert dlg.dest_dir == manual_dir
            dlg.combo_model.setCurrentIndex(0)
            dlg.txt_parts.setPlainText("1102Z42US0")  # Virgo
            assert dlg.dest_dir == manual_dir
            assert dlg.edit_dest.text() == str(manual_dir)
        finally:
            dlg.close()
            dlg.deleteLater()
            qapp.processEvents()

    def test_smart_suggestion_banner_refreshes_on_dest_and_radio_change(
        self, qapp: QApplication, tmp_path: Path
    ) -> None:
        cfg_file = tmp_path / "settings.json"
        proj_empty = tmp_path / "ProjEmpty"
        custom_with_plm = tmp_path / "CustomWithPLM"
        typed_empty = tmp_path / "TypedEmpty"
        for d in (proj_empty, custom_with_plm, typed_empty):
            d.mkdir()
        (custom_with_plm / "PLM_110C2MTTW0.xlsx").write_bytes(b"plm")
        cfg_file.write_text(json.dumps({"paths": {"show_bom_scan_suggestion": True}}), encoding="utf-8")

        dlg = PLMDownloadDialog(default_dir=proj_empty, config_path=cfg_file)
        dlg.show()
        qapp.processEvents()
        try:
            assert dlg.banner_frame.isVisible() is False

            # Browse to folder with PLM file -> banner appears!
            with patch("PyQt6.QtWidgets.QFileDialog.getExistingDirectory", return_value=str(custom_with_plm)):
                dlg._browse_dest_dir()
            assert dlg.banner_frame.isVisible() is True

            # Toggle back to empty project folder -> banner hides!
            dlg.rb_dest_project.setChecked(True)
            assert dlg.banner_frame.isVisible() is False

            # Toggle back to custom -> banner reappears!
            dlg.rb_dest_custom.setChecked(True)
            assert dlg.banner_frame.isVisible() is True

            # Type empty folder and finish editing -> banner hides!
            dlg.edit_dest.setText(str(typed_empty))
            dlg._on_dest_editing_finished()
            assert dlg.banner_frame.isVisible() is False
        finally:
            dlg.close()
            dlg.deleteLater()
            qapp.processEvents()

    def test_destination_preview_table_async_and_backup_full_path_and_cache_notice(
        self, qapp: QApplication, tmp_path: Path
    ) -> None:
        ws = tmp_path / "Workspace"
        existing_virgo = ws / "1102Z42US0"
        existing_virgo.mkdir(parents=True)
        bak_dir = ws / "backup_before_virgo_filter"
        bak_dir.mkdir(parents=True)
        (bak_dir / "PLM_1102Z42US0.xlsx").write_bytes(b"cached_raw")

        dlg = PLMDownloadDialog(default_dir=ws, initial_model="Virgo", config_path=tmp_path / "s.json")
        dlg.show()
        qapp.processEvents()
        try:
            # Multi-model batch: 1102Z42US0 (Virgo, existing), 110C3F3NL0 (Libra235ppm, unmatched -> subdir)
            dlg.txt_parts.setPlainText("1102Z42US0\n110C3F3NL0")

            # Backup preview shows FULL absolute paths (not just relative folder name)
            bak_html = dlg.lbl_backup_preview.text()
            assert str(ws) in bak_html
            assert "backup_before_virgo_filter" in bak_html
            assert "backup_before_libra235ppm_filter" in bak_html

            # Cache reuse notice visible when bypass=False and backup file exists
            assert dlg.lbl_backup_cache_notice.isVisible() is True
            assert "1102Z42US0" in dlg.lbl_backup_cache_notice.text()

            # Checking bypass hides the notice immediately (zero I/O)
            dlg.chk_bypass_backup_cache.setChecked(True)
            assert dlg.lbl_backup_cache_notice.isVisible() is False
            dlg.chk_bypass_backup_cache.setChecked(False)
            assert dlg.lbl_backup_cache_notice.isVisible() is True

            # Destination preview rows preserve input order (sortIndicator == -1 per AGENTS.md §1)
            assert dlg.dest_preview_table.isVisible() is True
            assert dlg.dest_preview_table.horizontalHeader().sortIndicatorSection() == -1
            assert dlg.dest_preview_table.rowCount() == 2
            assert dlg.dest_preview_table.item(0, 0).text() == "1102Z42US0"
            assert dlg.dest_preview_table.item(0, 3).data(Qt.ItemDataRole.UserRole) == "existing"
            assert str(existing_virgo) in dlg.dest_preview_table.item(0, 2).text()

            assert dlg.dest_preview_table.item(1, 0).text() == "110C3F3NL0"
            assert dlg.dest_preview_table.item(1, 3).data(Qt.ItemDataRole.UserRole) == "multi_model"
            assert str(ws / "Libra235ppm") in dlg.dest_preview_table.item(1, 2).text()

            # Verify true QThreadPool async execution off the main thread
            main_tid = threading.get_ident()
            worker_tids: list[int] = []
            real_fn = compute_destination_preview_and_backups

            def _spy_preview(*args, **kwargs):
                worker_tids.append(threading.get_ident())
                return real_fn(*args, **kwargs)

            with patch("src.gui.plm_download_dialog.compute_destination_preview_and_backups", side_effect=_spy_preview):
                dlg._run_destination_preview_scan(async_scan=True)
                assert dlg._preview_scan_ctrl.wait_for_idle(timeout_s=5.0)
            assert worker_tids and worker_tids[0] != main_tid
        finally:
            dlg.close()
            dlg.deleteLater()
            qapp.processEvents()


# =============================================================================
# P1.3 — Explicit User UX Choices (Auto-Prefill & Multi-Model Subfolder)
# =============================================================================


class TestP13UserUXChoices:
    def test_auto_prefill_txt_parts_from_step1_and_editable(
        self, qapp: QApplication, tmp_path: Path
    ) -> None:
        dlg = PLMDownloadDialog(
            default_dir=tmp_path,
            project_parts=["1102Z42US0", "110C3F3NL0", "1102Z42US0"],  # includes duplicate
            config_path=tmp_path / "settings.json",
        )
        try:
            assert dlg.txt_parts.isReadOnly() is False
            assert dlg.txt_parts.toPlainText().splitlines() == ["1102Z42US0", "110C3F3NL0"]
            assert len(dlg.current_items) == 2

            # User can freely edit/add/remove parts
            dlg.txt_parts.setPlainText("1102Z42US0\n110C242US0")
            assert [it.part_number for it in dlg.current_items] == ["1102Z42US0", "110C242US0"]
        finally:
            dlg.close()
            dlg.deleteLater()
            qapp.processEvents()

    def test_resolve_unmatched_fallback_dir_rules(self, tmp_path: Path) -> None:
        assert is_multi_model_batch(["Leo", "Leo"]) is False
        assert is_multi_model_batch(["Leo", "leo"]) is False
        assert is_multi_model_batch(["Leo", ""]) is False
        assert is_multi_model_batch(["Leo", "Iris2024"]) is True

        # Single model -> flat
        assert resolve_unmatched_fallback_dir(tmp_path, "Leo", multi_model=False) == tmp_path
        # Multi model -> <dest>/<Model>
        assert resolve_unmatched_fallback_dir(tmp_path, "Leo", multi_model=True) == tmp_path / "Leo"
        # Avoid double nesting when dest.name matches model case-insensitively
        leo_root = tmp_path / "LEO"
        assert resolve_unmatched_fallback_dir(leo_root, "Leo", multi_model=True) == leo_root
        assert resolve_unmatched_fallback_dir(leo_root, "Iris2024", multi_model=True) == leo_root / "Iris2024"
        # Unknown model stays flat
        assert resolve_unmatched_fallback_dir(tmp_path, "", multi_model=True) == tmp_path

    def test_worker_multi_model_unmatched_routes_into_model_subdirs_and_single_model_stays_flat(
        self, tmp_path: Path
    ) -> None:
        # 1. Multi-model batch (Leo + Iris2024 + unknown) with NO existing <PartCode> folders
        multi_root = tmp_path / "MultiRoot"
        multi_root.mkdir()
        plm_leo = multi_root / "PLM_T10C183NL1.xlsx"
        r3_iris = multi_root / "R3_110C2G2US1_08_12_2026.xls"
        plm_unk = multi_root / "PLM_999XXXX999.xlsx"
        plm_leo.write_bytes(b"leo_plm")
        r3_iris.write_bytes(b"iris_r3")
        plm_unk.write_bytes(b"unk_plm")

        worker = UnifiedBOMDownloadWorker(
            items=[
                BOMDownloadItem(part_number="T10C183NL1"),
                BOMDownloadItem(part_number="110C2G2US1"),
                BOMDownloadItem(part_number="999XXXX999"),
            ],
            mode=MODE_PLM,
            tc_account="vn_pe02",
            tc_auto_standardize=True,
            sap_plant="2200",
            sap_bom_usage="pp01",
            sap_alternative="01",
            sap_default_date=date(2026, 12, 8),
            custom_dates_map={},
            dest_dir=multi_root,
            model_name="Leo",
            part_model_map={"T10C183NL1": "Leo", "110C2G2US1": "Iris2024"},
            auto_route_workspace=True,
        )
        router = BOMWorkspaceRouter(max_depth=4)
        act_leo = worker._route_downloaded_file(router, plm_leo, "T10C183NL1", "PLM", model_name="Leo")
        act_iris = worker._route_downloaded_file(router, r3_iris, "110C2G2US1", "R3", model_name="Iris2024")
        act_unk = worker._route_downloaded_file(router, plm_unk, "999XXXX999", "PLM", model_name="Leo")

        assert act_leo is not None and act_leo.status == "unmatched"
        assert (multi_root / "Leo" / "PLM_T10C183NL1.xlsx").is_file()
        assert not plm_leo.exists()

        assert act_iris is not None and act_iris.status == "unmatched"
        assert (multi_root / "Iris2024" / "R3_110C2G2US1_08_12_2026.xls").is_file()
        assert not r3_iris.exists()

        # Unknown part stays flat at multi_root (NOT dumped into global self.model_name "Leo"!)
        assert act_unk is not None and act_unk.status == "unmatched"
        assert plm_unk.is_file()
        assert not (multi_root / "Leo" / "PLM_999XXXX999.xlsx").exists()

        # 2. Avoid double nesting when dest_root itself is named LEO
        leo_root = tmp_path / "LEO"
        leo_root.mkdir()
        p_leo2 = leo_root / "PLM_T10C183NL1.xlsx"
        p_leo2.write_bytes(b"leo2")
        worker_nest = UnifiedBOMDownloadWorker(
            items=[BOMDownloadItem(part_number="T10C183NL1"), BOMDownloadItem(part_number="110C2G2US1")],
            mode=MODE_PLM,
            tc_account="vn_pe02",
            tc_auto_standardize=True,
            sap_plant="2200",
            sap_bom_usage="pp01",
            sap_alternative="01",
            sap_default_date=date(2026, 12, 8),
            custom_dates_map={},
            dest_dir=leo_root,
            model_name="Leo",
            part_model_map={"T10C183NL1": "Leo", "110C2G2US1": "Iris2024"},
            auto_route_workspace=True,
        )
        worker_nest._route_downloaded_file(BOMWorkspaceRouter(max_depth=4), p_leo2, "T10C183NL1", "PLM", model_name="Leo")
        assert p_leo2.is_file()
        assert not (leo_root / "Leo").exists()

        # 3. Single-model batch -> stays flat directly under dest_root
        single_root = tmp_path / "SingleRoot"
        single_root.mkdir()
        p_single = single_root / "PLM_T10C183NL1.xlsx"
        p_single.write_bytes(b"single")
        worker_single = UnifiedBOMDownloadWorker(
            items=[BOMDownloadItem(part_number="T10C183NL1")],
            mode=MODE_PLM,
            tc_account="vn_pe02",
            tc_auto_standardize=True,
            sap_plant="2200",
            sap_bom_usage="pp01",
            sap_alternative="01",
            sap_default_date=date(2026, 12, 8),
            custom_dates_map={},
            dest_dir=single_root,
            model_name="Leo",
            part_model_map={"T10C183NL1": "Leo"},
            auto_route_workspace=True,
        )
        worker_single._route_downloaded_file(BOMWorkspaceRouter(max_depth=4), p_single, "T10C183NL1", "PLM", model_name="Leo")
        assert p_single.is_file()
        assert not (single_root / "Leo").exists()

    def test_worker_second_source_standalone_follows_multi_model_fallback(self, tmp_path: Path) -> None:
        import openpyxl

        def _seed_raw_ktct(path: Path, part_code: str) -> None:
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.append([
                "Level", "Level", "Item Type", "Name", "1st parts", "Quantity", "2nd BOM Flag",
                "Parts Text", "Notice No", "Revision", "Release Status", "Unit Of Measure",
                "Date Released", "Is Variant Item", "Assembly Indicator", "Parts Text",
                "Element Effectivities", "Occurrence Name", "Finish Type", "Safety Part",
                "Multibody", "Spare Part", "Technology Intent", "TCUID",
            ])
            ws.append([0, 0, "Parts", part_code, None, None, None, "IRIS MACHINE", None, "01", "Released"] + [None] * 12 + ["u0"])
            for i in range(1, 11):
                ws.append([1, 1, "Parts", f"302XC00{i:03d}", None, "1.000", "False", f"PART {i}", "N1", "01", "Released"] + [None] * 12 + [f"u{i}"])
            path.parent.mkdir(parents=True, exist_ok=True)
            wb.save(path)
            wb.close()

        unit = ResolvedSecondSourceUnit(
            parent_part="302XC00001",
            parent_name="DRUM UNIT",
            parent_qty=1.0,
            mbc_id="MBC_001",
            revision="01",
            sub_part_code="3V2XC58010",
            sub_item_name="DRUM SUB",
            boloc_model="Iris2024",
        )
        raw_sub_bak = tmp_path / "dummy_sub.xlsx"
        raw_sub_bak.write_bytes(b"sub")
        prep = PreparedSecondSourceBOM(
            unit=unit,
            standalone_rows_14=[
                ["Home"] + [f"C{i}" for i in range(1, 14)],
                [1, 0, "3V2XC58010", "3V2XC58010"] + [""] * 10,
            ],
            raw_backup_path=raw_sub_bak,
        )

        # Case A: Unmatched multi-model batch (Iris2024 + Leo) -> <dest>/Iris2024/SecondSource/110C2G2US1/
        dest = tmp_path / "BatchRoot"
        _seed_raw_ktct(dest / "backup_before_iris2024_filter" / "PLM_110C2G2US1.xlsx", "110C2G2US1")
        worker = UnifiedBOMDownloadWorker(
            items=[BOMDownloadItem(part_number="110C2G2US1"), BOMDownloadItem(part_number="T10C183NL1")],
            mode=MODE_PLM,
            tc_account="vn_pe02",
            tc_auto_standardize=True,
            sap_plant="2200",
            sap_bom_usage="pp01",
            sap_alternative="01",
            sap_default_date=date(2026, 12, 8),
            custom_dates_map={},
            dest_dir=dest,
            model_name="Iris2024",
            part_model_map={"110C2G2US1": "Iris2024", "T10C183NL1": "Leo"},
            apply_bolocbom=False,
            auto_route_workspace=True,
            download_iris_second_source=True,
        )
        with patch("src.gui.plm_download_dialog.load_second_source_manifest", return_value=[unit]), \
             patch.object(worker, "_prepare_iris_second_source_units", return_value=(None, [prep])), \
             patch("src.gui.plm_download_dialog.merge_second_sources_into_plm_file", return_value=1):
            worker._process_single_tc_part(
                part="110C2G2US1",
                tc_client=None,
                download_scratch=tmp_path / "scratch_a",
                tc_user="vn_pe02",
                tc_pass="vn_pe02",
                workspace_router=BOMWorkspaceRouter(max_depth=4),
            )
        assert (dest / "Iris2024" / "PLM_110C2G2US1.xlsx").is_file()
        assert (dest / "Iris2024" / "SecondSource" / "110C2G2US1" / "PLM_3V2XC58010.xlsx").is_file()
        assert not (dest / "Iris2024" / "SecondSource" / "PLM_3V2XC58010.xlsx").exists()
        assert not (dest / "SecondSource" / "110C2G2US1" / "PLM_3V2XC58010.xlsx").exists()

        # Case B: Matched existing <PartCode> folder -> <PartCode>/SecondSource/
        dest_b = tmp_path / "BatchMatched"
        mach_dir = dest_b / "110C2G2US1"
        mach_dir.mkdir(parents=True)
        _seed_raw_ktct(dest_b / "backup_before_iris2024_filter" / "PLM_110C2G2US1.xlsx", "110C2G2US1")
        worker_b = UnifiedBOMDownloadWorker(
            items=[BOMDownloadItem(part_number="110C2G2US1"), BOMDownloadItem(part_number="T10C183NL1")],
            mode=MODE_PLM,
            tc_account="vn_pe02",
            tc_auto_standardize=True,
            sap_plant="2200",
            sap_bom_usage="pp01",
            sap_alternative="01",
            sap_default_date=date(2026, 12, 8),
            custom_dates_map={},
            dest_dir=dest_b,
            model_name="Iris2024",
            part_model_map={"110C2G2US1": "Iris2024", "T10C183NL1": "Leo"},
            apply_bolocbom=False,
            auto_route_workspace=True,
            download_iris_second_source=True,
        )
        with patch("src.gui.plm_download_dialog.load_second_source_manifest", return_value=[unit]), \
             patch.object(worker_b, "_prepare_iris_second_source_units", return_value=(None, [prep])), \
             patch("src.gui.plm_download_dialog.merge_second_sources_into_plm_file", return_value=1):
            worker_b._process_single_tc_part(
                part="110C2G2US1",
                tc_client=None,
                download_scratch=tmp_path / "scratch_b",
                tc_user="vn_pe02",
                tc_pass="vn_pe02",
                workspace_router=BOMWorkspaceRouter(max_depth=4),
            )
        assert (mach_dir / "PLM_110C2G2US1.xlsx").is_file()
        assert (mach_dir / "SecondSource" / "PLM_3V2XC58010.xlsx").is_file()

    def test_project_mode_trigger_download_does_not_pollute_last_download_dir(
        self, qapp: QApplication, tmp_path: Path
    ) -> None:
        cfg_file = tmp_path / "settings.json"
        proj_dir = tmp_path / "ActiveProject"
        standalone_dir = tmp_path / "SavedStandalone"
        new_custom_dir = tmp_path / "NewStandalone"
        for d in (proj_dir, standalone_dir, new_custom_dir):
            d.mkdir()
        cfg_file.write_text(
            json.dumps({"paths": {"last_download_dir": str(standalone_dir)}}),
            encoding="utf-8",
        )
        dlg = PLMDownloadDialog(default_dir=proj_dir, initial_model="Virgo", config_path=cfg_file)
        try:
            dlg.txt_parts.setPlainText("1102Z42US0")
            with patch("src.gui.plm_download_dialog.UnifiedBOMDownloadWorker"), \
                 patch("src.gui.plm_download_dialog.QThread"):
                dlg._trigger_download(MODE_PLM)
            saved1 = json.loads(cfg_file.read_text(encoding="utf-8"))
            assert saved1["paths"]["last_download_dir"] == str(standalone_dir)

            dlg._set_ui_busy(False)
            dlg.rb_dest_custom.setChecked(True)
            dlg.edit_dest.setText(str(new_custom_dir))
            with patch("src.gui.plm_download_dialog.UnifiedBOMDownloadWorker"), \
                 patch("src.gui.plm_download_dialog.QThread"):
                dlg._trigger_download(MODE_PLM)
            saved2 = json.loads(cfg_file.read_text(encoding="utf-8"))
            assert saved2["paths"]["last_download_dir"] == str(new_custom_dir)
        finally:
            dlg.close()
            dlg.deleteLater()
            qapp.processEvents()


# =============================================================================
# P1.4 — Routing, Step 1/Step 2 Alignment & Async SMB Guards
# =============================================================================


class TestP14RoutingAndAsyncGuards:
    def test_is_canonical_so_sanh_root_leaf_only_and_default_dir_no_blind_append(self) -> None:
        canonical = Path(r"\\fstvn01.kdtvn.local\Data\4A\SO SANH PLM-CTTT-R3")
        subfolder = Path(r"\\fstvn01.kdtvn.local\Data\4A\SO SANH PLM-CTTT-R3\LEO\DMT_BOM")
        model_sub = Path(r"\\fstvn01.kdtvn.local\Data\4A\SO SANH PLM-CTTT-R3\Virgo2")
        custom = Path(r"D:\Projects\MyBatch")

        assert is_canonical_so_sanh_root(canonical) is True
        assert is_canonical_so_sanh_root(subfolder) is False
        assert is_canonical_so_sanh_root(model_sub) is False
        assert is_canonical_so_sanh_root(custom) is False

        # Canonical root + single model -> appends /<model>
        assert _resolve_download_default_dir(canonical, "Virgo", ["Virgo"]) == canonical / "Virgo"
        # Canonical root + multi model -> stays at canonical root
        assert _resolve_download_default_dir(canonical, "Virgo", ["Leo", "Iris2024"]) == canonical
        # Specific project subfolder -> NEVER appends /<model>
        assert _resolve_download_default_dir(subfolder, "Iris2024", ["Iris2024"]) == subfolder
        assert _resolve_download_default_dir(model_sub, "Virgo", ["Virgo"]) == model_sub
        assert _resolve_download_default_dir(custom, "Virgo", ["Virgo"]) == custom

    def test_resume_project_from_info_preserves_bom_suffix_consistently(
        self, qapp: QApplication, tmp_path: Path
    ) -> None:
        container = tmp_path / "LEO" / "DMT_BOM"
        m_dir = container / "T10C183NL1"
        m_dir.mkdir(parents=True)
        cfg = tmp_path / "settings.json"

        view = LeaderWorkspaceView(base_dir=tmp_path, config_path=cfg)
        try:
            view.resume_project_from_info({
                "folder_path": str(container),
                "model_name": "Leo",
                "stage": "DMT",
                "is_container": True,
                "machines": [{"machine_code": "T10C183NL1", "model_name": "Leo", "folder_path": str(m_dir)}],
            })
            assert view.state.base_dir == container
            assert view.step1_widget.edit_base_dir.text() == str(container)
            assert get_persisted_workspace_base_dir(config_path=cfg) == container
        finally:
            view.close()
            view.deleteLater()
            qapp.processEvents()

    def test_sync_state_skips_excluded_rows_and_open_dialog_routes_dest_once(
        self, qapp: QApplication, tmp_path: Path
    ) -> None:
        ws = tmp_path / "LEO" / "DMT_BOM"
        active_dir = ws / "1102Z42US0"
        excluded_dir = ws / "110C3F3NL0"
        external_dl = tmp_path / "ExternalDL"
        for d in (active_dir, excluded_dir, external_dl):
            d.mkdir(parents=True)

        view = LeaderWorkspaceView(base_dir=tmp_path, config_path=tmp_path / "settings.json")
        try:
            s1 = view.step1_widget
            s1.edit_base_dir.setText(str(ws))
            s1.machine_table.setRowCount(0)
            s1._add_machine_row(code="1102Z42US0", model_name="Virgo", is_excluded=False)
            s1._add_machine_row(code="110C3F3NL0", model_name="Libra235ppm", is_excluded=True)

            # Verify sync_state_from_ui skips resolve_existing_machine_dir for excluded row
            resolved_codes: list[str] = []
            from src.gui import leader_view as lv_mod
            real_resolve = lv_mod.resolve_existing_machine_dir

            def _spy_resolve(base, mod, code, *args, **kwargs):
                resolved_codes.append(code)
                return real_resolve(base, mod, code, *args, **kwargs)

            with patch("src.gui.leader_view.resolve_existing_machine_dir", side_effect=_spy_resolve):
                s1.sync_state_from_ui(inspect_files=False)
            assert "1102Z42US0" in resolved_codes
            assert "110C3F3NL0" not in resolved_codes

            # Clear state.machines to simulate launching from toolbar BEFORE clicking Next Step
            view.state.machines.clear()

            captured_init: dict = {}
            deleted_flag = {"deleted": False}

            class _FakeDownloadDialog:
                def __init__(self, **kwargs):
                    captured_init.update(kwargs)
                    self.dest_dir = external_dl

                def exec(self):
                    # Simulate user switching to external_dl and downloading PLM_1102Z42US0.xlsx
                    (external_dl / "PLM_1102Z42US0.xlsx").write_bytes(b"fresh_plm")
                    return 1

                def deleteLater(self):
                    deleted_flag["deleted"] = True
                    # Simulate C++ deletion after deleteLater so reading after would fail
                    del self.dest_dir

            auto_route_calls: list[dict] = []
            real_auto_route = view.step2_widget._auto_route_model_files_to_machine_dirs

            def _spy_auto_route(*args, **kwargs):
                auto_route_calls.append(kwargs)
                return real_auto_route(*args, **kwargs)

            with patch("src.gui.plm_download_dialog.PLMDownloadDialog", _FakeDownloadDialog), \
                 patch.object(view.step2_widget, "_auto_route_model_files_to_machine_dirs", side_effect=_spy_auto_route):
                view._open_plm_download_dialog()

            assert deleted_flag["deleted"] is True
            # Step 1 synced, excluded part filtered out of both project_parts and known_machine_dirs
            assert captured_init["project_parts"] == ["1102Z42US0"]
            assert "110C3F3NL0" not in captured_init["known_machine_dirs"]
            assert captured_init["default_dir"] == ws  # not ws / model_name!
            # Called ONLY ONCE with dlg.dest_dir (read before deleteLater!)
            assert len(auto_route_calls) == 1
            assert auto_route_calls[0]["extra_source_dirs"] == [external_dl]
            # File was actually routed from external_dl into active_dir!
            assert (active_dir / "PLM_1102Z42US0.xlsx").is_file()
            assert not (external_dl / "PLM_1102Z42US0.xlsx").exists()
        finally:
            view.close()
            view.deleteLater()
            qapp.processEvents()

    def test_route_downloaded_file_passes_model_name_and_use_cache_true(self, tmp_path: Path) -> None:
        plm = tmp_path / "PLM_110C2G2US1.xlsx"
        plm.write_bytes(b"data")
        worker = UnifiedBOMDownloadWorker(
            items=[BOMDownloadItem(part_number="110C2G2US1")],
            mode=MODE_PLM,
            tc_account="vn_pe02",
            tc_auto_standardize=True,
            sap_plant="2200",
            sap_bom_usage="pp01",
            sap_alternative="01",
            sap_default_date=date(2026, 12, 8),
            custom_dates_map={},
            dest_dir=tmp_path,
            model_name="Iris2024",
            part_model_map={"110C2G2US1": "Iris2024"},
            auto_route_workspace=True,
        )
        router = BOMWorkspaceRouter(max_depth=4)
        with patch.object(router, "route_file", wraps=router.route_file) as spy_route:
            worker._route_downloaded_file(router, plm, "110C2G2US1", "PLM", model_name="Iris2024")
        assert spy_route.call_count == 1
        _, kw = spy_route.call_args
        assert kw["model_name"] == "Iris2024"
        assert kw["use_cache"] is True

    def test_bom_scan_dialog_custom_browse_does_not_mix_extra_roots_and_runs_async(
        self, qapp: QApplication, tmp_path: Path
    ) -> None:
        proj_root = tmp_path / "ProjRoot"
        extra_root = tmp_path / "ExtraRoot"
        custom_root = tmp_path / "CustomRoot"
        for d in (proj_root, extra_root, custom_root):
            d.mkdir()
        (extra_root / "1102Z42US0").mkdir()
        (extra_root / "1102Z42US0" / "PLM_1102Z42US0.xlsx").write_bytes(b"proj")
        (custom_root / "PLM_110C3F3NL0.xlsx").write_bytes(b"custom")

        dlg = BOMScanDialog(
            dest_dir=proj_root,
            project_parts=["1102Z42US0"],
            extra_roots=[extra_root],
            config_path=tmp_path / "settings.json",
        )
        try:
            # Initially includes extra_root
            assert [it.part_number for it in dlg._scanned_items] == ["1102Z42US0"]

            # Explicitly browse custom_root -> MUST NOT mix extra_root's 1102Z42US0!
            with patch("PyQt6.QtWidgets.QFileDialog.getExistingDirectory", return_value=str(custom_root)):
                dlg._browse_scan_dir()
            assert [it.part_number for it in dlg._scanned_items] == ["110C3F3NL0"]

            # Verify async execution runs on worker thread
            main_tid = threading.get_ident()
            tids: list[int] = []
            from src.gui import plm_download_dialog as pdd_mod
            real_scan = pdd_mod.scan_bom_directory

            def _spy_scan(*a, **kw):
                tids.append(threading.get_ident())
                return real_scan(*a, **kw)

            with patch("src.gui.plm_download_dialog.scan_bom_directory", side_effect=_spy_scan):
                dlg._refresh_scan(async_scan=True)
                assert dlg._scan_ctrl.wait_for_idle(timeout_s=5.0)
            assert tids and tids[0] != main_tid
        finally:
            dlg.close()
            dlg.deleteLater()
            qapp.processEvents()

    def test_set_ui_busy_locks_all_inputs_and_restores_mode_lock(
        self, qapp: QApplication, tmp_path: Path
    ) -> None:
        dlg = PLMDownloadDialog(default_dir=tmp_path, config_path=tmp_path / "settings.json")
        try:
            dlg._set_ui_busy(True)
            for w in (
                dlg.edit_dest,
                dlg.btn_browse,
                dlg.rb_dest_project,
                dlg.rb_dest_custom,
                dlg.txt_parts,
                dlg.combo_model,
                dlg.combo_account,
                dlg.edit_sap_plant,
                dlg.edit_sap_usage,
                dlg.edit_sap_alt,
                dlg.date_sap_valid,
                dlg.chk_sap_auto_logout,
                dlg.chk_custom_dates,
                dlg.date_table,
            ):
                assert w.isEnabled() is False, f"{w} was not disabled when busy=True"

            # Restore in project mode: btn_browse stays disabled & edit_dest stays readOnly!
            dlg._set_ui_busy(False)
            assert dlg.rb_dest_project.isEnabled() is True
            assert dlg.rb_dest_custom.isEnabled() is True
            assert dlg.txt_parts.isEnabled() is True
            assert dlg.combo_model.isEnabled() is True
            assert dlg.combo_account.isEnabled() is True
            assert dlg.edit_sap_plant.isEnabled() is True
            assert dlg.edit_sap_usage.isEnabled() is True
            assert dlg.edit_sap_alt.isEnabled() is True
            assert dlg.date_sap_valid.isEnabled() is True
            assert dlg.chk_sap_auto_logout.isEnabled() is True
            assert dlg.edit_dest.isEnabled() is True
            assert dlg.edit_dest.isReadOnly() is True
            assert dlg.btn_browse.isEnabled() is False

            # Restore in custom mode: btn_browse enabled & edit_dest editable
            dlg.rb_dest_custom.setChecked(True)
            dlg._set_ui_busy(True)
            assert dlg.btn_browse.isEnabled() is False
            dlg._set_ui_busy(False)
            assert dlg.btn_browse.isEnabled() is True
            assert dlg.edit_dest.isReadOnly() is False
        finally:
            dlg.close()
            dlg.deleteLater()
            qapp.processEvents()

    def test_populate_date_table_preserves_custom_edited_dates(
        self, qapp: QApplication, tmp_path: Path
    ) -> None:
        dlg = PLMDownloadDialog(default_dir=tmp_path, config_path=tmp_path / "settings.json")
        try:
            dlg.date_sap_valid.setDate(QDate(2026, 12, 8))
            dlg.txt_parts.setPlainText("1102Z42US0\n110C3F3NL0")
            dlg.chk_custom_dates.setChecked(True)

            dw0 = dlg.date_table.cellWidget(0, 2)
            assert isinstance(dw0, QDateEdit)
            dw0.setDate(QDate(2026, 12, 25))

            # Add a third part -> edited date for 1102Z42US0 MUST be preserved!
            dlg.txt_parts.setPlainText("1102Z42US0\n110C3F3NL0\n110C242US0")
            eff = dlg._get_effective_custom_dates()
            assert eff["1102Z42US0"] == date(2026, 12, 25)
            assert eff["110C3F3NL0"] == date(2026, 12, 8)
            assert eff["110C242US0"] == date(2026, 12, 8)

            # Change global default date -> edited part stays 2026-12-25, others update!
            dlg.date_sap_valid.setDate(QDate(2026, 12, 15))
            eff2 = dlg._get_effective_custom_dates()
            assert eff2["1102Z42US0"] == date(2026, 12, 25)
            assert eff2["110C3F3NL0"] == date(2026, 12, 15)
            assert eff2["110C242US0"] == date(2026, 12, 15)
        finally:
            dlg.close()
            dlg.deleteLater()
            qapp.processEvents()

    def test_send_diagnostic_log_manual_uses_async_upload(
        self, qapp: QApplication, tmp_path: Path
    ) -> None:
        dlg = PLMDownloadDialog(default_dir=tmp_path, config_path=tmp_path / "settings.json")
        try:
            with patch("src.core.error_telemetry.upload_diagnostic_report_async", return_value="LOG-TEST-001") as m_async, \
                 patch("src.core.error_telemetry.upload_diagnostic_report") as m_sync, \
                 patch.object(QMessageBox, "information") as m_info:
                dlg._send_diagnostic_log_manual()
            assert m_async.call_count == 1
            m_sync.assert_not_called()
            assert m_info.call_count == 1
            assert "LOG-TEST-001" in dlg.log_box.toPlainText()
        finally:
            dlg.close()
            dlg.deleteLater()
            qapp.processEvents()

    def test_trigger_download_and_sync_loose_guard_offline_unc_and_run_async(
        self, qapp: QApplication, tmp_path: Path
    ) -> None:
        clear_unc_host_cache()
        dlg = PLMDownloadDialog(default_dir=tmp_path, config_path=tmp_path / "settings.json")
        try:
            dlg.txt_parts.setPlainText("1102Z42US0")
            dlg.rb_dest_custom.setChecked(True)
            dlg.edit_dest.setText(r"\\offline_p1_dl\share\dir")
            with patch("socket.create_connection", side_effect=OSError("offline")), \
                 patch.object(QMessageBox, "critical") as m_crit:
                dlg._trigger_download(MODE_PLM)
            assert m_crit.call_count == 1

            # Async loose-file sync executes on background QThreadPool
            src_dir = tmp_path / "LooseSrc"
            mach_dir = tmp_path / "1102Z42US0"
            src_dir.mkdir()
            mach_dir.mkdir()
            (src_dir / "PLM_1102Z42US0.xlsx").write_bytes(b"loose_data")
            dlg.rb_dest_project.setChecked(True)

            main_tid = threading.get_ident()
            tids: list[int] = []
            real_sync = BOMWorkspaceRouter.sync_loose_files_in_directory

            def _spy_sync(self_r, *a, **kw):
                tids.append(threading.get_ident())
                return real_sync(self_r, *a, **kw)

            with patch("PyQt6.QtWidgets.QFileDialog.getExistingDirectory", return_value=str(src_dir)), \
                 patch.object(BOMWorkspaceRouter, "sync_loose_files_in_directory", _spy_sync), \
                 patch.object(QMessageBox, "information"):
                dlg._on_sync_loose_files_clicked(async_scan=True)
                assert dlg._sync_loose_ctrl.wait_for_idle(timeout_s=5.0)
            assert tids and tids[0] != main_tid
            assert (mach_dir / "PLM_1102Z42US0.xlsx").is_file()
            assert not (src_dir / "PLM_1102Z42US0.xlsx").exists()
        finally:
            dlg.close()
            dlg.deleteLater()
            qapp.processEvents()

    def test_retranslate_ui_updates_new_p1_controls_without_smb_io(
        self, qapp: QApplication, tmp_path: Path
    ) -> None:
        i18n = get_i18n()
        orig = i18n.current_language
        bak = tmp_path / "backup_before_virgo_filter"
        bak.mkdir()
        (bak / "PLM_1102Z42US0.xlsx").write_bytes(b"raw")
        dlg = PLMDownloadDialog(
            default_dir=tmp_path,
            project_parts=["1102Z42US0"],
            config_path=tmp_path / "settings.json",
        )
        try:
            texts: dict[str, str] = {}
            with patch("src.gui.plm_download_dialog.scan_bom_directory") as m_scan, \
                 patch("src.gui.plm_download_dialog.compute_destination_preview_and_backups") as m_prev:
                for lang in ("vi", "ja", "zh"):
                    i18n.set_language(lang)
                    texts[lang] = dlg.rb_dest_project.text()
                    assert dlg.rb_dest_custom.text().strip() != ""
                    assert dlg.dest_preview_table.horizontalHeaderItem(0).text().strip() != ""
                m_scan.assert_not_called()
                m_prev.assert_not_called()
            assert len(set(texts.values())) == 3
        finally:
            i18n.set_language(orig)
            dlg.close()
            dlg.deleteLater()
            qapp.processEvents()

    def test_create_model_folder_structure_no_double_nesting_under_so_sanh_subfolder(
        self, qapp: QApplication, tmp_path: Path
    ) -> None:
        sub = tmp_path / "SO SANH PLM-CTTT-R3" / "LEO" / "DMT_BOM"
        sub.mkdir(parents=True)
        canonical = tmp_path / "SO SANH PLM-CTTT-R3"
        view = LeaderWorkspaceView(base_dir=sub, config_path=tmp_path / "settings.json")
        try:
            view.step1_widget.edit_base_dir.setText(str(sub))
            view.state.base_dir = sub
            created_sub = view.step1_widget.create_model_folder_structure(model_name="Leo")
            # Subfolder inside SO SANH PLM-CTTT-R3 MUST NOT trigger stage/YYYY.MM hierarchy
            assert created_sub == sub / "Leo"

            view.state.base_dir = canonical
            created_canon = view.step1_widget.create_model_folder_structure(model_name="Leo")
            # Canonical leaf SO SANH PLM-CTTT-R3 DOES use <Model>/<Stage>/<YYYY.MM>
            assert created_canon.parent.parent == canonical / "Leo"
        finally:
            view.close()
            view.deleteLater()
            qapp.processEvents()

    def test_on_model_selection_changed_and_worker_execute_guard_offline_unc(
        self, qapp: QApplication, tmp_path: Path
    ) -> None:
        clear_unc_host_cache()
        dlg = PLMDownloadDialog(default_dir=tmp_path, config_path=tmp_path / "settings.json")
        try:
            dlg.rb_dest_custom.setChecked(True)
            dlg._project_workspace_dir = None  # force SO_SANH_BASE_DIR fallback branch
            dlg._default_base_dir = None
            with patch("socket.create_connection", side_effect=OSError("offline")):
                dlg._on_model_selection_changed(0)
            assert dlg.dest_dir is not None
        finally:
            dlg.close()
            dlg.deleteLater()
            qapp.processEvents()

        # Worker _execute_run fails fast on incomplete & offline UNC without calling mkdir
        emitted: list[tuple[bool, str]] = []
        w_offline = UnifiedBOMDownloadWorker(
            items=[BOMDownloadItem(part_number="1102Z42US0")],
            mode=MODE_PLM,
            tc_account="vn_pe02",
            tc_auto_standardize=True,
            sap_plant="2200",
            sap_bom_usage="pp01",
            sap_alternative="01",
            sap_default_date=date(2026, 12, 8),
            custom_dates_map={},
            dest_dir=Path(r"\\offline_worker_host\share\out"),
            model_name="Virgo",
        )
        w_offline.finished.connect(lambda ok, msg: emitted.append((ok, msg)))
        with patch("socket.create_connection", side_effect=OSError("offline")):
            w_offline.run()
        assert len(emitted) == 1 and emitted[0][0] is False


class TestP1ReviewRegressions:
    """Regression tests covering edge cases found during skeptical Round 2 review."""

    def test_scan_bom_directory_and_router_never_call_raw_exists_on_offline_unc(
        self, tmp_path: Path
    ) -> None:
        clear_unc_host_cache()
        raw_hits: list[str] = []
        orig_exists = Path.exists

        def _spy_exists(p_self: Path) -> bool:
            s = str(p_self)
            if "offline_unc_guard_test" in s:
                raw_hits.append(s)
                return False
            return orig_exists(p_self)

        with patch("socket.create_connection", side_effect=OSError("offline")), \
             patch.object(Path, "exists", _spy_exists):
            res = scan_bom_directory(
                Path(r"\\offline_unc_guard_test\share\Virgo"),
                extra_parts=["1102Z42US0"],
            )
            assert [r.part_number for r in res] == ["1102Z42US0"]
            found = BOMWorkspaceRouter(max_depth=4).resolve_target_folder(
                "1102Z42US0",
                tmp_path,
                known_machine_dirs={"1102Z42US0": Path(r"\\offline_unc_guard_test\share\1102Z42US0")},
                extra_roots=[Path(r"\\offline_unc_guard_test\share\root")],
                use_cache=True,
            )
            assert found is None

        assert raw_hits == []

    def test_leader_view_close_disposes_persist_base_dir_ctrl(
        self, qapp: QApplication, tmp_path: Path
    ) -> None:
        view = LeaderWorkspaceView(base_dir=tmp_path, config_path=tmp_path / "s.json")
        try:
            assert view.step1_widget._persist_base_dir_ctrl._disposed is False
            view.close()
            assert view.step1_widget._persist_base_dir_ctrl._disposed is True
        finally:
            view.deleteLater()
            qapp.processEvents()

    def test_sync_state_and_debounce_normalize_short_unc_host(
        self, qapp: QApplication, tmp_path: Path
    ) -> None:
        clear_unc_host_cache()
        with patch("socket.create_connection", side_effect=OSError("offline")):
            view = LeaderWorkspaceView(base_dir=tmp_path, config_path=tmp_path / "s.json")
            try:
                view.step1_widget.edit_base_dir.setText(r"\\fstvn01\Data\Share\LEO\DMT_BOM")
                view.step1_widget._on_base_dir_debounce_timeout()
                assert str(view.state.base_dir) == r"\\fstvn01.kdtvn.local\Data\Share\LEO\DMT_BOM"

                view.step1_widget.sync_state_from_ui(inspect_files=False, resolve_dirs=False)
                assert str(view.state.base_dir) == r"\\fstvn01.kdtvn.local\Data\Share\LEO\DMT_BOM"
            finally:
                view.close()
                view.deleteLater()
                qapp.processEvents()

    def test_pytest_default_settings_path_isolated_per_test_node(
        self, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        monkeypatch.setenv("PYTEST_CURRENT_TEST", "tests/unit/test_a.py::test_one (setup)")
        p_setup = get_default_settings_path()
        monkeypatch.setenv("PYTEST_CURRENT_TEST", "tests/unit/test_a.py::test_one (call)")
        p_call = get_default_settings_path()
        monkeypatch.setenv("PYTEST_CURRENT_TEST", "tests/unit/test_b.py::test_two (call)")
        p_other = get_default_settings_path()
        assert p_setup == p_call
        assert p_call != p_other

    def test_custom_radio_persisted_empty_dir_isolates_banner_and_preserves_unsaved_edit(
        self, qapp: QApplication, tmp_path: Path
    ) -> None:
        proj = tmp_path / "ProjWithSub"
        mach = proj / "1102Z42US0"
        mach.mkdir(parents=True)
        (mach / "PLM_1102Z42US0.xlsx").write_bytes(b"plm")
        empty_custom = tmp_path / "EmptyCustom"
        typed_custom = tmp_path / "TypedNoBlur"
        empty_custom.mkdir()
        typed_custom.mkdir()
        cfg = tmp_path / "s.json"
        cfg.write_text(
            json.dumps({"paths": {"last_download_dir": str(empty_custom), "show_bom_scan_suggestion": True}}),
            encoding="utf-8",
        )
        dlg = PLMDownloadDialog(
            default_dir=proj,
            config_path=cfg,
            extra_workspace_roots=[proj],
            known_machine_dirs={"1102Z42US0": mach},
        )
        dlg.show()
        qapp.processEvents()
        try:
            assert dlg.banner_frame.isVisible() is True
            # Toggling to persisted empty custom folder must NOT leak project's banner
            dlg.rb_dest_custom.setChecked(True)
            assert dlg.banner_frame.isVisible() is False

            # Unsaved typed edit survives toggling to project mode and back
            dlg.edit_dest.setText(str(typed_custom))
            dlg.rb_dest_project.setChecked(True)
            dlg.rb_dest_custom.setChecked(True)
            assert dlg.dest_dir == typed_custom

            # Incomplete UNC triggers offline status in preview and is NOT persisted
            dlg.txt_parts.setPlainText("1102Z42US0")
            dlg.edit_dest.setText(r"\\fstvn01")
            dlg._on_dest_editing_finished()
            assert dlg.dest_preview_table.item(0, 3).data(Qt.ItemDataRole.UserRole) == "offline"
            saved = json.loads(cfg.read_text(encoding="utf-8"))
            assert saved["paths"]["last_download_dir"] == str(empty_custom)
        finally:
            dlg.close()
            dlg.deleteLater()
            qapp.processEvents()

    def test_settings_dialog_sanitizes_incomplete_unc_and_empty_base_dir(
        self, qapp: QApplication, tmp_path: Path
    ) -> None:
        cfg = tmp_path / "settings.json"
        valid_dir = tmp_path / "ValidWS"
        valid_dir.mkdir()
        cfg.write_text(json.dumps({"paths": {"base_dir": str(valid_dir)}}), encoding="utf-8")

        sd = SettingsDialog(config_path=cfg)
        try:
            sd.base_dir_edit.setText(r"\\fstvn01")
            sd.save_and_close()
            assert json.loads(cfg.read_text(encoding="utf-8"))["paths"]["base_dir"] == str(valid_dir)
            assert sd.base_dir_edit.text() == str(valid_dir)

            sd.base_dir_edit.setText("")
            sd.save_and_close()
            expected_def = str(_get_default_leader_base_dir())
            assert json.loads(cfg.read_text(encoding="utf-8"))["paths"]["base_dir"] == expected_def
            assert sd.base_dir_edit.text() == expected_def
        finally:
            sd.close()
            sd.deleteLater()
            qapp.processEvents()

    def test_offline_so_sanh_fallback_is_absolute_and_scan_dialog_default_uses_persisted_base(
        self, qapp: QApplication, tmp_path: Path
    ) -> None:
        clear_unc_host_cache()
        cfg = tmp_path / "s.json"
        persisted_ws = tmp_path / "PersistedWS"
        persisted_ws.mkdir()
        cfg.write_text(json.dumps({"paths": {"base_dir": str(persisted_ws)}}), encoding="utf-8")

        dlg = PLMDownloadDialog(default_dir=tmp_path, initial_model="Virgo", config_path=cfg)
        try:
            dlg.rb_dest_custom.setChecked(True)
            dlg._project_workspace_dir = None
            dlg._default_base_dir = None
            with patch("socket.create_connection", side_effect=OSError("offline")):
                dlg._on_model_selection_changed(0)
            assert dlg.dest_dir.is_absolute()
            assert "fstvn01.kdtvn.local" in str(dlg.dest_dir).lower()
        finally:
            dlg.close()
            dlg.deleteLater()
            qapp.processEvents()

        scan_dlg = BOMScanDialog(dest_dir=None, config_path=cfg)
        try:
            assert scan_dlg.dest_dir == persisted_ws
        finally:
            scan_dlg.close()
            scan_dlg.deleteLater()
            qapp.processEvents()

    def test_multi_model_variant_subdirs_discovered_and_routed_across_scanner_sync_and_step2(
        self, qapp: QApplication, tmp_path: Path
    ) -> None:
        # 1. scan_bom_directory sees <dest>/<Model>/PLM_*.xlsx and skips backup_before_*
        multi = tmp_path / "MultiDL"
        (multi / "LeoPRT").mkdir(parents=True)
        (multi / "Iris2024").mkdir(parents=True)
        (multi / "backup_before_virgo_filter").mkdir(parents=True)
        (multi / "LeoPRT" / "PLM_T10C183NL1.xlsx").write_bytes(b"leo")
        (multi / "Iris2024" / "PLM_110C2G2US1.xlsx").write_bytes(b"iris")
        (multi / "backup_before_virgo_filter" / "PLM_1102Z42US0.xlsx").write_bytes(b"bak")

        scanned = scan_bom_directory(multi)
        assert sorted(s.part_number for s in scanned) == ["110C2G2US1", "T10C183NL1"]

        # 2. Step 2 _auto_route_model_files_to_machine_dirs routes ExtDL/LeoPRT even when Step 1 says model="Leo"
        ws = tmp_path / "WS"
        m_dir = ws / "Leo" / "T10C183NL1"
        m_dir.mkdir(parents=True)
        view = LeaderWorkspaceView(base_dir=ws, config_path=tmp_path / "s.json")
        try:
            view.step1_widget.machine_table.setRowCount(0)
            view.step1_widget._add_machine_row(code="T10C183NL1", model_name="Leo", is_excluded=False)
            view.step1_widget.machine_table.item(0, 2).setText("Leo")
            view.step1_widget.sync_state_from_ui(inspect_files=False)
            view.step2_widget._auto_route_model_files_to_machine_dirs(extra_source_dirs=[multi])
            assert (m_dir / "PLM_T10C183NL1.xlsx").is_file()
            assert not (multi / "LeoPRT" / "PLM_T10C183NL1.xlsx").exists()

            # 3. Step 2 refresh_sourcing_table(auto_route=True) routes WS/LeoPRT/R3_*.xls
            (ws / "LeoPRT").mkdir(parents=True)
            (ws / "LeoPRT" / "R3_T10C183NL1_08_12_2026.xls").write_bytes(b"r3")
            view.step2_widget.refresh_sourcing_table(async_scan=False, auto_route=True)
            assert (m_dir / "R3_T10C183NL1_08_12_2026.xls").is_file()
        finally:
            view.close()
            view.deleteLater()
            qapp.processEvents()

        # 4. 1-Click Sync router with include_model_subdirs=True routes Iris2024/PLM_110C2G2US1.xlsx
        iris_dir = ws / "110C2G2US1"
        iris_dir.mkdir(parents=True)
        summary = BOMWorkspaceRouter(max_depth=4).sync_loose_files_in_directory(
            source_dir=multi,
            workspace_roots=[ws, multi],
            known_machine_dirs={"110C2G2US1": iris_dir},
            remove_outer_source=True,
            include_model_subdirs=True,
        )
        assert summary.placed_count == 1
        assert (iris_dir / "PLM_110C2G2US1.xlsx").is_file()
        assert (multi / "backup_before_virgo_filter" / "PLM_1102Z42US0.xlsx").is_file()

    def test_zero_byte_backup_ignored_in_preview_and_sap_r3_multi_model_and_locked_replace(
        self, tmp_path: Path
    ) -> None:
        bak = tmp_path / "backup_before_virgo_filter"
        bak.mkdir()
        (bak / "PLM_1102Z42US0.xlsx").write_bytes(b"")
        prev = compute_destination_preview_and_backups(
            parts=["1102Z42US0"],
            part_model_map={"1102Z42US0": "Virgo"},
            default_model="Virgo",
            dest_dir=tmp_path,
        )
        assert prev["backup_hits"] == []

        # Full MODE_SAP worker loop with mocked CS12Service splits multi-model batch
        sap_out = tmp_path / "SapMulti"
        sap_out.mkdir()
        w_sap = UnifiedBOMDownloadWorker(
            items=[BOMDownloadItem(part_number="T10C183NL1"), BOMDownloadItem(part_number="110C2G2US1")],
            mode=MODE_SAP,
            tc_account="vn_pe02",
            tc_auto_standardize=True,
            sap_plant="2200",
            sap_bom_usage="pp01",
            sap_alternative="01",
            sap_default_date=date(2026, 12, 8),
            custom_dates_map={},
            dest_dir=sap_out,
            model_name="Leo",
            sap_auto_logout=False,
            part_model_map={"T10C183NL1": "Leo", "110C2G2US1": "Iris2024"},
        )

        class _FakeRes:
            def __init__(self, fp: Path) -> None:
                self.success = True
                self.execution_time_sec = 0.05
                self.file_path = fp
                self.error_message = ""

        class _FakeCS12:
            def __init__(self, **_kw) -> None:
                pass

            def execute_cs12_and_export(self, params) -> _FakeRes:
                out = params.destination_dir / f"R3_{params.material}_08_12_2026.xls"
                out.write_bytes(b"r3_bytes")
                return _FakeRes(out)

        class _FakeConn:
            def __init__(self, **_kw) -> None:
                pass

            def get_or_create_session(self) -> object:
                return object()

        done: list[tuple[bool, str]] = []
        w_sap.finished.connect(lambda ok, msg: done.append((ok, msg)))
        with patch("src.automation.sap.connection.SAPConnectionManager", _FakeConn), \
             patch("src.automation.sap.cs12.CS12Service", _FakeCS12), \
             patch("src.gui.plm_download_dialog._minimize_sap_window"):
            w_sap._execute_run(2)
        assert done and done[0][0] is True
        assert (sap_out / "Leo" / "R3_T10C183NL1_08_12_2026.xls").is_file()
        assert (sap_out / "Iris2024" / "R3_110C2G2US1_08_12_2026.xls").is_file()

        # Locked destination file (PermissionError) leaves source & existing target intact, zero .tmp leftovers
        lock_root = tmp_path / "LockRoot"
        (lock_root / "Leo").mkdir(parents=True)
        src = lock_root / "PLM_T10C183NL1.xlsx"
        dst = lock_root / "Leo" / "PLM_T10C183NL1.xlsx"
        src.write_bytes(b"fresh")
        dst.write_bytes(b"locked_old")
        w_lock = UnifiedBOMDownloadWorker(
            items=[BOMDownloadItem(part_number="T10C183NL1"), BOMDownloadItem(part_number="110C2G2US1")],
            mode=MODE_PLM,
            tc_account="vn_pe02",
            tc_auto_standardize=True,
            sap_plant="2200",
            sap_bom_usage="pp01",
            sap_alternative="01",
            sap_default_date=date(2026, 12, 8),
            custom_dates_map={},
            dest_dir=lock_root,
            model_name="Leo",
            part_model_map={"T10C183NL1": "Leo", "110C2G2US1": "Iris2024"},
        )
        with patch.object(Path, "replace", side_effect=PermissionError("locked by Excel")):
            w_lock._route_downloaded_file(BOMWorkspaceRouter(max_depth=4), src, "T10C183NL1", "PLM", model_name="Leo")
        assert src.read_bytes() == b"fresh"
        assert dst.read_bytes() == b"locked_old"
        assert list((lock_root / "Leo").glob("*.tmp")) == []


