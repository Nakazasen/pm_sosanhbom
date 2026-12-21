"""Comprehensive unit & regression tests for v1.2.9 fixes (Rounds 1, 2, and 3).

Covers:
- Round 1A: MachineDictService 3-char Unit/Kit/RPS lookup (TVC0LM2510/20/30 -> Spica,
  TVC17Z1210/2510 -> LeoMFP), 4-char & non-'0' code priority (C2KA vs 0C2K, V3YH, TV3Y),
  fail-closed ambiguity on 03YH / 3YH without hint_path, and hint_path tie-breaking.
- Round 1B: PLMDownloadDialog & UnifiedBOMDownloadWorker fail-closed model resolution
  (no silent fallback to _initial_model / 'Virgo' / distinct_models[0]), dest_dir path
  fallback with dynamic badge/preview updates, backup_before_raw_filter, BolocBom skip
  preserving '31C0L25750 - BUSH EXIT', and persisted-dir key hygiene.
- Round 2A: LeaderView._auto_pickup_outer_bom_files() PermissionError crash guard
  preserving source file & notifying user safely.
- Round 2B: CS12Service retry outside `except` block preventing __context__ chain leak
  of RPC error onto COM 619 control-not-found, direct classifier guard, and Children.Count<=1 guard.
- Round 2C: SAPConnectionManager._terminate_saplogon_processes() & zombie restart in
  reconnect() / ensure_saplogon_running().
- Round 2D: _find_visible_tc_export_panel() excluding generic `, form` & structured
  KTCT_Trong diagnostic warning logs.
- Round 3A: Atomic temp-file write in TC24 cached backup branch & skipping useless TC24
  browser retry on PermissionError / file-lock errors.
- Round 3B: Separating ENOSPC / WinError 112 disk-full OSError from UpdateSecurityError
  and returning localized AppUpdateError message.
- Round 3C: Whitespace-stripped model normalization in BOMFilterManager.add_rule() and
  BOMFilterConfigDialog._on_add_model(), plus dry-run-by-default ghost cleanup helper.
- Round 3D: 'trash-2' icon fix in LeaderView machine table context menu.
"""

from __future__ import annotations

from datetime import date
import errno
import json
import logging
import os
from pathlib import Path
import sqlite3
from typing import Any, List
from unittest.mock import MagicMock, patch
import zipfile

import openpyxl
import pytest

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from PyQt6.QtCore import QThread
from PyQt6.QtWidgets import QApplication, QInputDialog, QMessageBox

from src.automation.sap.connection import SAPConnectionManager
from src.automation.sap.cs12 import CS12Service
from src.automation.sap.models import CS12Params
from src.core.bom_filter_manager import BOMFilterManager
from src.gui.bom_filter_dialog import BOMFilterConfigDialog
from src.gui.leader_view import LeaderWorkspaceView, MachineTarget
from src.gui.plm_download_dialog import (
    BOMDownloadItem,
    MODE_PLM,
    PLMDownloadDialog,
    UnifiedBOMDownloadWorker,
    _find_visible_tc_export_panel,
    ensure_ktct_trong_arrangement,
)
from src.services.app_updates import AppUpdateError, AppUpdateManager
from src.services.bom_workspace_router import BOMWorkspaceRouter
from src.services.machine_dict_service import MachineDictService
from src.services.update_security import (
    SafeArchiveExtractor,
    UpdateSecurityError,
    compute_file_sha256,
    is_disk_full_error,
)
from src.ui.i18n import t


@pytest.fixture(scope="module")
def qapp() -> QApplication:
    app = QApplication.instance()
    if app is None:
        app = QApplication([])
    yield app
    app.processEvents()


def _write_dict_workbook(path: Path, rows: list[list[Any]]) -> Path:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Master"
    ws.append(["Tên máy", "Kiểu", "Thương hiệu", "Mã máy", "Thông số kĩ thuật"])
    for r in rows:
        ws.append(r)
    wb.save(path)
    wb.close()
    return path


def _write_raw_spica_unit_24col(path: Path, part_code: str = "TVC0LM2520") -> Path:
    """Create a realistic 24-column TC24 raw export containing 31C0L25750 (BUSH EXIT) and 31C0L25710 (ROLLER EXIT)."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append([
        "Level", "Level", "Item Type", "Name", "1st parts", "Quantity", "2nd BOM Flag",
        "Parts Text", "Notice No", "Revision", "Release Status", "Unit Of Measure",
        "Date Released", "Is Variant Item", "Assembly Indicator", "Parts Text",
        "Element Effectivities", "Occurrence Name", "Finish Type", "Safety Part",
        "Multibody", "Spare Part", "Technology Intent", "TCUID",
    ])
    rows = [
        [0, 0, "Parts", part_code, None, None, None, "FK EXIT UNIT", None, "01", "Released"] + [None] * 12 + ["u0"],
        [1, 1, "Parts", "31C0L25750", None, "2.000", "False", "BUSH EXIT", "N1", "01", "Released"] + [None] * 12 + ["u1"],
        [1, 1, "Parts", "31C0L25710", None, "1.000", "False", "ROLLER EXIT", "N1", "01", "Released"] + [None] * 12 + ["u2"],
        [2, 2, "Parts", "31C0L25900", None, "1.000", "False", "SHAFT EXIT", "N1", "01", "Released"] + [None] * 12 + ["u3"],
        [2, 2, "Parts", "31C0L25910", None, "1.000", "False", "PULLEY EXIT", "N1", "01", "Released"] + [None] * 12 + ["u4"],
        [1, 1, "Parts", "31C0L25010", None, "1.000", "False", "FRAME EXIT", "N1", "01", "Released"] + [None] * 12 + ["u5"],
        [1, 1, "Parts", "31C0L25020", None, "1.000", "False", "GUIDE EXIT UPPER", "N1", "01", "Released"] + [None] * 12 + ["u6"],
        [1, 1, "Parts", "31C0L25030", None, "1.000", "False", "GUIDE EXIT LOWER", "N1", "01", "Released"] + [None] * 12 + ["u7"],
        [1, 1, "Parts", "31C0L25040", None, "4.000", "False", "SCREW M3", "N1", "01", "Released"] + [None] * 12 + ["u8"],
        [1, 1, "Parts", "31C0L25050", None, "1.000", "False", "SPRING EXIT", "N1", "01", "Released"] + [None] * 12 + ["u9"],
        [1, 1, "Parts", "31C0L25060", None, "1.000", "False", "ACTUATOR EXIT", "N1", "01", "Released"] + [None] * 12 + ["u10"],
    ]
    for r in rows:
        ws.append(r)
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)
    wb.close()
    return path


# =============================================================================
# Round 1A: MachineDictService 3-char Unit/Kit Lookup & Ambiguity Fail-Closed
# =============================================================================


class TestMachineDictServiceUnitKitAndAmbiguity:
    def test_unit_kit_3char_lookup_spica_and_leo(self) -> None:
        svc = MachineDictService()
        assert svc.load() is True

        for code in ("TVC0LM2510", "TVC0LM2520", "TVC0LM2530", "3VC0LM2510", "31C0L25750", "T1C0LM2520"):
            info = svc.extract_and_lookup_material(code)
            assert info is not None, f"Expected Spica for {code}"
            assert info.machine_name == "Spica"
            assert svc.get_model_for_machine_code(code) == "Spica"

        for code in ("TVC17Z1210", "TVC17Z2510", "3VC17Z1210"):
            info = svc.extract_and_lookup_material(code)
            assert info is not None, f"Expected LeoMFP for {code}"
            assert info.machine_name == "LeoMFP"
            assert svc.get_model_for_machine_code(code) == "LeoMFP"

    def test_non_unit_prefix_and_short_code_do_not_false_match(self) -> None:
        svc = MachineDictService()
        assert svc.load() is True
        assert svc.extract_and_lookup_material("XXC0LM2520") is None
        assert svc.extract_and_lookup_material("TVC0L12") is None
        assert svc.extract_and_lookup_material("") is None

    def test_4char_priority_and_fail_closed_collision_with_hint_path(
        self, tmp_path: Path, caplog: pytest.LogCaptureFixture
    ) -> None:
        xlsx = _write_dict_workbook(
            tmp_path / "custom_dict.xlsx",
            [
                ["Spica", None, None, "0C0L; 0C0M", None],
                ["Spica", "DupRow", None, "0C0L", None],  # Same model duplicate must NOT conflict
                ["Iris 2024", None, "H", "0C2K; 0C2G", None],
                ["Iris GSA", None, None, "C2KA", None],
                ["PF Iris", None, None, "03YH", None],
                ["Iris PF TW", None, None, "03YH", None],
                ["PF3YH", None, None, "V3YH", None],
                ["Iris TV3Y", None, None, "TV3Y", None],
            ],
        )

        with caplog.at_level(logging.WARNING, logger="src.services.machine_dict_service"):
            svc = MachineDictService(excel_path=xlsx)
            assert svc.load() is True

        # Collision logged for 03YH, NOT for same-model duplicate 0C0L
        assert any("03YH" in rec.message and "PFIris" in rec.message and "IrisPFTW" in rec.message for rec in caplog.records)
        assert not any("0C0L" in rec.message for rec in caplog.records)

        # Same-model duplicate 0C0L still resolves uniquely to Spica
        assert svc.get_model_for_machine_code("TVC0LM2520") == "Spica"

        # Strategy 1 & 2 preserve exact anchored 4-char priority AND prevent serial-tail hijacking
        assert svc.get_model_for_machine_code("110C2K2US0") == "Iris2024"
        assert svc.get_model_for_machine_code("11C2KA2US0") == "IrisGSA"
        assert svc.get_model_for_machine_code("C2KA998877") == "IrisGSA"
        assert svc.get_model_for_machine_code("3V3YH12345") == "PF3YH"
        assert svc.get_model_for_machine_code("TV3YH12345") == "IrisTV3Y"
        assert svc.get_model_for_machine_code("TVC0L0C2K0") == "Spica"
        assert svc.get_model_for_machine_code("31C0L0C2G0") == "Spica"

        # Ambiguous 4-char 03YH & 3-char 3YH fail closed without hint_path
        assert svc.lookup_machine_code("03YH") is None
        assert svc.extract_and_lookup_material("1103YH1234") is None
        assert svc.extract_and_lookup_material("T13YH12345") is None
        assert svc.get_model_for_machine_code("1103YH1234") == ""

        # hint_path disambiguates cleanly when path names one candidate
        assert svc.get_model_for_machine_code("1103YH1234", hint_path=r"D:\BOM\Iris PF TW\PMT") == "IrisPFTW"
        assert svc.get_model_for_machine_code("1103YH1234", hint_path=r"D:\BOM\PF Iris\PMT") == "PFIris"
        assert svc.get_model_for_machine_code("T13YH12345", hint_path=r"D:\BOM\PF3YH\T13YH12345") == "PF3YH"
        assert svc.get_model_for_machine_code("1103YH1234", hint_path=r"D:\BOM\Generic\PMT") == ""


# =============================================================================
# Round 1B: PLMDownloadDialog & Worker Fail-Closed Model Resolution
# =============================================================================


class TestPLMDownloadFailClosedModelAndPathFallback:
    def test_unknown_code_in_auto_mode_never_inherits_initial_virgo(
        self, qapp: QApplication, tmp_path: Path
    ) -> None:
        generic_dir = tmp_path / "GenericFolder"
        generic_dir.mkdir()
        cfg = tmp_path / "settings.json"

        dlg = PLMDownloadDialog(
            default_dir=generic_dir,
            initial_model="Virgo",
            config_path=cfg,
        )
        try:
            dlg.txt_parts.setPlainText("ZZZ9999999")
            assert dlg.combo_model.currentIndex() == 0
            assert dlg.get_selected_or_detected_model_name() == ""
            assert dlg.get_current_model_name() == ""
            assert dlg.get_persisted_dir_model_key() == ""
            assert dlg._build_current_part_model_map() == {}
            preview_html = dlg.lbl_backup_preview.text()
            assert "backup_before_raw_filter" in preview_html
            assert "backup_before_virgo_filter" not in preview_html
            assert not dlg.lbl_model_badge.isHidden()

            # Verify _trigger_download propagates fail-closed parameters to worker
            with patch.object(QThread, "start", lambda self: None):
                dlg._trigger_download(MODE_PLM)
                assert dlg.worker is not None
                assert dlg.worker.model_name == ""
                assert dlg.worker.explicit_model_selected is False
                assert dlg.worker.part_model_map == {}
                dlg._clean_up_thread()
        finally:
            dlg.close()
            dlg.deleteLater()
            qapp.processEvents()

    def test_dest_dir_path_fallback_and_dynamic_browse_refresh(
        self, qapp: QApplication, tmp_path: Path
    ) -> None:
        generic_dir = tmp_path / "Generic"
        spica_dir = tmp_path / "RPS" / "FK Spica" / "PMT" / "ZZZ9999999"
        generic_dir.mkdir(parents=True)
        spica_dir.mkdir(parents=True)
        cfg = tmp_path / "settings.json"

        dlg = PLMDownloadDialog(
            default_dir=generic_dir,
            initial_model="Virgo",
            config_path=cfg,
        )
        try:
            dlg.txt_parts.setPlainText("ZZZ9999999")
            assert dlg.get_selected_or_detected_model_name() == ""
            assert "backup_before_raw_filter" in dlg.lbl_backup_preview.text()

            # Browse to FK Spica folder -> immediately updates badge & backup preview
            with patch(
                "PyQt6.QtWidgets.QFileDialog.getExistingDirectory",
                return_value=str(spica_dir),
            ):
                dlg._browse_dest_dir()

            assert dlg.get_selected_or_detected_model_name() == "Spica"
            assert "Spica" in dlg.lbl_model_badge.text()
            assert "backup_before_spica_filter" in dlg.lbl_backup_preview.text()
            assert "backup_before_virgo_filter" not in dlg.lbl_backup_preview.text()
            saved = json.loads(cfg.read_text(encoding="utf-8"))
            assert saved["paths"]["last_download_dirs_by_model"].get("Spica") == str(spica_dir)
            assert "Virgo" not in saved["paths"].get("last_download_dirs_by_model", {})
        finally:
            dlg.close()
            dlg.deleteLater()
            qapp.processEvents()

    def test_spica_tvc0lm_and_mixed_batch_do_not_leak_model(
        self, qapp: QApplication, tmp_path: Path
    ) -> None:
        generic_dir = tmp_path / "Generic"
        generic_dir.mkdir()
        dlg = PLMDownloadDialog(
            default_dir=generic_dir,
            initial_model="Virgo",
            config_path=tmp_path / "s.json",
        )
        try:
            # 1. TVC0LM2520 / TVC0LM2530 directly resolve to Spica (even with initial_model='Virgo')
            dlg.txt_parts.setPlainText("TVC0LM2520\nTVC0LM2530")
            assert dlg.get_selected_or_detected_model_name() == "Spica"
            assert "backup_before_spica_filter" in dlg.lbl_backup_preview.text()
            assert "backup_before_virgo_filter" not in dlg.lbl_backup_preview.text()

            # 2. Mixed batch (Virgo + unknown): _detected_model_name stays None; unknown stays raw
            dlg.txt_parts.setPlainText("1102Z42US0\nZZZ9999999")
            assert dlg._detected_model_name is None
            part_map = dlg._build_current_part_model_map()
            assert part_map == {"1102Z42US0": "Virgo"}
            assert "ZZZ9999999" not in part_map
            preview_html = dlg.lbl_backup_preview.text()
            assert "backup_before_virgo_filter" in preview_html
            assert "backup_before_raw_filter" in preview_html
        finally:
            dlg.close()
            dlg.deleteLater()
            qapp.processEvents()

    def test_worker_skips_bolocbom_and_preserves_bush_exit_when_model_unknown(
        self, tmp_path: Path
    ) -> None:
        dest = tmp_path / "GenericOut"
        part = "ZZZ9999999"
        _write_raw_spica_unit_24col(dest / "backup_before_raw_filter" / f"PLM_{part}.xlsx", part_code=part)

        # Even if caller passes model_name="Virgo" with explicit_model_selected=False, worker MUST fail closed!
        worker = UnifiedBOMDownloadWorker(
            items=[BOMDownloadItem(part_number=part)],
            mode=MODE_PLM,
            tc_account="vn_pe02",
            tc_auto_standardize=True,
            sap_plant="2200",
            sap_bom_usage="pp01",
            sap_alternative="01",
            sap_default_date=date(2026, 12, 21),
            custom_dates_map={},
            dest_dir=dest,
            model_name="Virgo",
            part_model_map={},
            apply_bolocbom=True,
            auto_route_workspace=False,
            download_iris_second_source=False,
            explicit_model_selected=False,
        )
        logs: List[str] = []
        worker.log_message.connect(logs.append)

        with patch("src.core.model_pruner.ModelPruner.prune_file") as m_prune:
            worker.run()
            assert m_prune.call_count == 0

        assert any(t("plm_download.worker_log_bolocbom_skipped_unknown", part=part) in m for m in logs)
        out_file = dest / f"PLM_{part}.xlsx"
        assert out_file.is_file()
        wb = openpyxl.load_workbook(out_file, data_only=True)
        try:
            ws = wb.active
            part_codes = [str(ws.cell(r, 4).value or "") for r in range(2, ws.max_row + 1)]
            assert "31C0L25750" in part_codes  # BUSH EXIT preserved!
        finally:
            wb.close()

    def test_worker_resolves_tvc0lm2520_to_spica_not_virgo(self, tmp_path: Path) -> None:
        dest = tmp_path / "GenericOut"
        part = "TVC0LM2520"
        _write_raw_spica_unit_24col(dest / "backup_before_spica_filter" / f"PLM_{part}.xlsx", part_code=part)

        worker = UnifiedBOMDownloadWorker(
            items=[BOMDownloadItem(part_number=part)],
            mode=MODE_PLM,
            tc_account="vn_pe02",
            tc_auto_standardize=True,
            sap_plant="2200",
            sap_bom_usage="pp01",
            sap_alternative="01",
            sap_default_date=date(2026, 12, 21),
            custom_dates_map={},
            dest_dir=dest,
            model_name="Virgo",
            part_model_map={},
            apply_bolocbom=True,
            auto_route_workspace=False,
            download_iris_second_source=False,
            explicit_model_selected=False,
        )
        seen_models: list[str] = []

        def _spy_prune(self_pruner: Any, *, input_path: Path, output_path: Path, model_name: str, create_backup: bool = False) -> dict[str, Any]:
            seen_models.append(model_name)
            return {"rules_count": 1, "final_rows": 8}

        with patch("src.core.model_pruner.ModelPruner.prune_file", _spy_prune):
            worker.run()

        assert seen_models == ["Spica"]

    def test_rps_unit_explicit_override_and_trilingual_retranslate(
        self, qapp: QApplication, tmp_path: Path
    ) -> None:
        from src.ui.i18n import get_i18n

        generic_dir = tmp_path / "Generic"
        spica_dir = tmp_path / "RPS" / "FK Spica" / "PMT"
        generic_dir.mkdir(parents=True)
        spica_dir.mkdir(parents=True)

        # 1. TVC17Z1210 (2nd NAS victim) resolves to LeoMFP instead of Virgo
        dlg = PLMDownloadDialog(default_dir=generic_dir, initial_model="Virgo", config_path=tmp_path / "s.json")
        i18n = get_i18n()
        orig_lang = i18n.current_language
        try:
            dlg.txt_parts.setPlainText("TVC17Z1210")
            assert dlg.get_selected_or_detected_model_name() == "LeoMFP"
            assert "backup_before_leomfp_filter" in dlg.lbl_backup_preview.text()

            # 2. Trilingual retranslate_ui updates raw backup preview & path-detected badge cleanly
            dlg.txt_parts.setPlainText("ZZZ9999999")
            for lang, expected_tok in (("ja", "スキップ"), ("zh", "跳过"), ("vi", "bỏ qua")):
                i18n.set_language(lang)
                assert expected_tok in dlg.lbl_backup_preview.text()

            dlg.dest_dir = spica_dir
            dlg._refresh_detected_model_state()
            for lang, expected_tok in (("ja", "フォルダパス"), ("zh", "文件夹路径"), ("vi", "đường dẫn thư mục")):
                i18n.set_language(lang)
                assert expected_tok in dlg.lbl_model_badge.text()
        finally:
            i18n.set_language(orig_lang)
            dlg.close()
            dlg.deleteLater()
            qapp.processEvents()

        # 3. Worker with explicit_model_selected=True MUST run BolocBom even for unrecognized code
        part = "ZZZ9999999"
        _write_raw_spica_unit_24col(generic_dir / "backup_before_spica_filter" / f"PLM_{part}.xlsx", part_code=part)
        worker = UnifiedBOMDownloadWorker(
            items=[BOMDownloadItem(part_number=part)],
            mode=MODE_PLM,
            tc_account="vn_pe02",
            tc_auto_standardize=True,
            sap_plant="2200",
            sap_bom_usage="pp01",
            sap_alternative="01",
            sap_default_date=date(2026, 12, 21),
            custom_dates_map={},
            dest_dir=generic_dir,
            model_name="Spica",
            part_model_map={},
            apply_bolocbom=True,
            auto_route_workspace=False,
            download_iris_second_source=False,
            explicit_model_selected=True,
        )
        seen_explicit: list[str] = []

        def _spy_prune_explicit(
            self_pruner: Any,
            *,
            input_path: Path,
            output_path: Path,
            model_name: str,
            create_backup: bool = False,
        ) -> dict[str, Any]:
            seen_explicit.append(model_name)
            return {"rules_count": 1, "final_rows": 8}

        with patch("src.core.model_pruner.ModelPruner.prune_file", _spy_prune_explicit):
            worker.run()
        assert seen_explicit == ["Spica"]


# =============================================================================
# Round 2A & 3D: LeaderView Auto-Pickup Crash Guard & Icon Fix
# =============================================================================


class TestLeaderViewAutoPickupAndIcon:
    def test_auto_pickup_permission_error_does_not_crash_or_delete_source(
        self, qapp: QApplication, tmp_path: Path, caplog: pytest.LogCaptureFixture
    ) -> None:
        m_dir = tmp_path / "Spica" / "TVC0LM2520"
        m_dir.mkdir(parents=True)
        outer_plm = tmp_path / "Spica" / "PLM_TVC0LM2520.xlsx"
        outer_plm.write_bytes(b"outer_new_data")
        existing_dest = m_dir / "PLM_TVC0LM2520.xlsx"
        existing_dest.write_bytes(b"locked_by_excel")

        view = LeaderWorkspaceView(base_dir=tmp_path, config_path=tmp_path / "settings.json")
        try:
            view.state.machines = [
                MachineTarget(machine_code="TVC0LM2520", model_name="Spica", folder_path=m_dir)
            ]
            orig_replace = Path.replace

            def _locked_replace(self_p: Path, target: Path) -> Path:
                if self_p.name.startswith(".~pickup_"):
                    raise PermissionError(errno.EACCES, "File is open in Excel", str(target))
                return orig_replace(self_p, target)

            with caplog.at_level(logging.WARNING), patch.object(Path, "replace", _locked_replace):
                view.step4_widget._auto_pickup_outer_bom_files()

            # Source file must remain intact; temp file must be cleaned up; status warns user
            assert outer_plm.is_file()
            assert outer_plm.read_bytes() == b"outer_new_data"
            assert not (m_dir / ".~pickup_PLM_TVC0LM2520.xlsx.tmp").exists()
            assert "PLM_TVC0LM2520.xlsx" in view.step4_widget.lbl_bom_status.text()
        finally:
            view.close()
            view.deleteLater()
            qapp.processEvents()

    def test_machine_table_context_menu_uses_trash_2_icon(self) -> None:
        src_text = (Path(__file__).resolve().parents[2] / "src" / "gui" / "leader_view.py").read_text(encoding="utf-8")
        assert 'get_styled_icon("trash")' not in src_text
        assert 'get_styled_icon("trash-2")' in src_text


# =============================================================================
# Round 2B & 2C: SAP CS12 __context__ Chain Fix & Zombie Reconnect
# =============================================================================


class TestSAPCS12ContextChainAndZombieReconnect:
    def test_control_619_with_rpc_context_is_not_classified_as_rpc(self) -> None:
        rpc_err = Exception(-2147023170, "The remote procedure call failed.", None, None)
        ctrl_619 = Exception(
            -2147352567,
            "Exception occurred.",
            (619, "SAP Frontend Server", "The control could not be found by id.", None, 0, 0),
            None,
        )
        ctrl_619.__context__ = rpc_err
        assert CS12Service._is_rpc_or_session_error(ctrl_619) is False

    def test_rpc_retry_with_step8_com_619_succeeds(self, tmp_path: Path) -> None:
        """Exact production bug repro: RPC fail -> reconnect -> retry hits COM 619 on wnd[2] -> MUST succeed."""
        dead_session = MagicMock()
        dead_session.findById.side_effect = Exception(
            -2147023170, "The remote procedure call failed.", None, None
        )

        mat = "3V2YJ58070"
        dest_dir = tmp_path / mat
        dest_dir.mkdir(parents=True)
        expected_file = dest_dir / f"R3_{mat}_21_12_2026.xls"

        fresh_session = MagicMock()
        fresh_session.Children.Count = 2  # Force Step 8 wnd[2] probe to fire

        def _fresh_find(eid: str) -> Any:
            if eid == "wnd[2]/usr/btnSPOP-OPTION1":
                raise Exception(
                    -2147352567,
                    "Exception occurred.",
                    (619, "SAP Frontend Server", "The control could not be found by id.", None, 0, 0),
                    None,
                )
            elem = MagicMock()
            elem.Text = ""
            elem.MessageType = "S"
            if eid == "wnd[1]/tbar[0]/btn[0]":
                elem.press.side_effect = lambda: expected_file.write_text("EXPORTED_OK", encoding="utf-8")
            return elem

        fresh_session.findById.side_effect = _fresh_find

        conn_mgr = MagicMock()
        conn_mgr.reconnect.return_value = fresh_session

        svc = CS12Service(session=dead_session, connection_manager=conn_mgr)
        params = CS12Params(
            material=mat,
            destination_dir=dest_dir,
            valid_date=date(2026, 12, 21),
        )
        res = svc.execute_cs12_and_export(params)
        assert res.success is True
        assert res.file_path == expected_file
        assert conn_mgr.reconnect.call_count == 1

    def test_step8_skips_wnd2_probe_when_children_count_is_one(self, tmp_path: Path) -> None:
        mat = "110C103NL0"
        dest_dir = tmp_path / mat
        dest_dir.mkdir(parents=True)
        expected_file = dest_dir / f"R3_{mat}_21_12_2026.xls"
        expected_file.write_text("DATA", encoding="utf-8")

        probed_ids: list[str] = []
        sess = MagicMock()
        sess.Children.Count = 1

        def _find(eid: str) -> Any:
            probed_ids.append(eid)
            elem = MagicMock()
            elem.Text = ""
            elem.MessageType = "S"
            return elem

        sess.findById.side_effect = _find
        svc = CS12Service(session=sess)
        res = svc.execute_cs12_and_export(
            CS12Params(material=mat, destination_dir=dest_dir, valid_date=date(2026, 12, 21))
        )
        assert res.success is True
        assert "wnd[2]/usr/btnSPOP-OPTION1" not in probed_ids

    def test_reconnect_terminates_zombie_and_relaunches_once(self) -> None:
        state = {"terminated": 0, "launched": 0}
        mock_app = MagicMock()
        mock_app.Connections.Count = 1
        mock_conn = MagicMock()
        mock_conn.Description = "P1J(ERP60-AWS)-VN"
        mock_conn.Children.Count = 1
        mock_sess = MagicMock()
        mock_sess.findById.return_value = MagicMock()
        mock_conn.Children.side_effect = lambda idx: mock_sess
        mock_app.Connections.side_effect = lambda idx: mock_conn

        mock_gui_auto = MagicMock()
        mock_gui_auto.GetScriptingEngine.return_value = mock_app

        mock_com = MagicMock()

        def _get_object(_name: str) -> Any:
            # ROT unavailable until zombie is terminated & relaunched
            if state["launched"] >= 1:
                return mock_gui_auto
            raise Exception("ROT entry missing")

        mock_com.GetObject.side_effect = _get_object

        mgr = SAPConnectionManager(
            com_provider=mock_com,
            process_checker=lambda: True,
            process_launcher=lambda _p: state.__setitem__("launched", state["launched"] + 1),
        )
        with (
            patch.object(
                mgr,
                "_terminate_saplogon_processes",
                side_effect=lambda: state.__setitem__("terminated", state["terminated"] + 1) or 1,
            ),
            patch("src.automation.sap.connection.time.sleep", return_value=None),
            patch(
                "src.automation.sap.connection.time.time",
                side_effect=[0.0, 0.1, 10.0, 10.5, 11.0, 11.5, 12.0, 12.5, 13.0],
            ),
        ):
            sess = mgr.reconnect(timeout_sec=30.0)

        assert sess is mock_sess
        assert state["terminated"] == 1
        assert state["launched"] == 1

    def test_ensure_saplogon_relaunches_if_process_exits_mid_wait(self) -> None:
        state = {"running": True, "launched": 0}
        mock_app = MagicMock()
        mock_gui_auto = MagicMock()
        mock_gui_auto.GetScriptingEngine.return_value = mock_app

        mock_com = MagicMock()

        def _get_object(_name: str) -> Any:
            if state["launched"] >= 1:
                return mock_gui_auto
            # Process crashes/exits after initial check
            state["running"] = False
            raise Exception("ROT entry missing")

        mock_com.GetObject.side_effect = _get_object

        def _launch(_p: str) -> None:
            state["launched"] += 1
            state["running"] = True

        mgr = SAPConnectionManager(
            com_provider=mock_com,
            process_checker=lambda: state["running"],
            process_launcher=_launch,
        )
        with (
            patch.object(mgr, "_terminate_saplogon_processes") as m_term,
            patch("src.automation.sap.connection.time.sleep", return_value=None),
            patch(
                "src.automation.sap.connection.time.time",
                side_effect=[0.0, 0.1, 10.0, 10.5, 11.0, 11.5],
            ),
        ):
            mgr.ensure_saplogon_running(timeout_sec=15.0, allow_zombie_restart=False)

        assert mgr.app is mock_app
        assert state["launched"] == 1
        m_term.assert_not_called()


# =============================================================================
# Round 2D & 3A: KTCT_Trong Selector/Logs, Atomic Cache Write, No Retry on Lock
# =============================================================================


class TestTC24KTCTAndHardening:
    def test_find_visible_tc_export_panel_ignores_generic_form_and_hidden_panel(self) -> None:
        seen_selectors: list[str] = []
        hidden_panel = MagicMock()
        hidden_panel.is_displayed.return_value = False
        visible_panel = MagicMock()
        visible_panel.is_displayed.return_value = True

        driver = MagicMock()

        def _find_elements(_by: Any, selector: str) -> list[Any]:
            seen_selectors.append(selector)
            return [hidden_panel, visible_panel]

        driver.find_elements.side_effect = _find_elements
        chosen = _find_visible_tc_export_panel(driver)

        assert chosen is visible_panel
        assert seen_selectors == ["form.sw-command-panel, div.sw-right-dialog form"]
        assert ", form" not in seen_selectors[0]

    def test_ktct_trong_emits_structured_diagnostic_warning_when_missing(
        self, caplog: pytest.LogCaptureFixture
    ) -> None:
        driver = MagicMock()
        panel = MagicMock()
        panel.text = "Template: Custom"

        tmpl_inp = MagicMock()
        tmpl_inp.get_attribute.side_effect = lambda k: "Custom" if k == "value" else ""
        tmpl_inp.is_displayed.return_value = True

        arr_btn = MagicMock()
        arr_btn.is_displayed.return_value = True

        menu_default = MagicMock()
        menu_default.is_displayed.return_value = True
        menu_default.text = "Default"
        menu_default.tag_name = "li"
        menu_default.get_attribute.return_value = "menuitem"

        menu_other = MagicMock()
        menu_other.is_displayed.return_value = True
        menu_other.text = "PE_Custom_Other"
        menu_other.tag_name = "li"
        menu_other.get_attribute.return_value = "menuitem"

        def _panel_find(_by: Any, sel: str) -> list[Any]:
            if "Template" in sel:
                return [tmpl_inp]
            if "Arm0ArrangeViewConfigs" in sel:
                return [arr_btn]
            return []

        def _driver_find(_by: Any, sel: str) -> list[Any]:
            if "sw-popup li" in sel:
                return [menu_default, menu_other]
            return []

        panel.find_elements.side_effect = _panel_find
        driver.find_elements.side_effect = _driver_find

        with (
            caplog.at_level(logging.WARNING, logger="src.gui.plm_download_dialog"),
            patch("src.gui.plm_download_dialog.time.sleep", return_value=None),
        ):
            ok = ensure_ktct_trong_arrangement(driver, panel, MagicMock())

        assert ok is False
        diag_msgs = [r.message for r in caplog.records if "KTCT_Trong diagnostic" in r.message]
        assert diag_msgs
        assert "Custom" in diag_msgs[0]
        assert "Default" in diag_msgs[0]
        assert "PE_Custom_Other" in diag_msgs[0]

    def test_cached_backup_uses_atomic_tmp_and_cleans_up_on_permission_error(
        self, tmp_path: Path
    ) -> None:
        dest = tmp_path / "Spica"
        part = "TVC0LM2520"
        _write_raw_spica_unit_24col(dest / "backup_before_spica_filter" / f"PLM_{part}.xlsx", part_code=part)
        existing_out = dest / f"PLM_{part}.xlsx"
        existing_out.write_bytes(b"EXISTING_TARGET_INTACT")

        worker = UnifiedBOMDownloadWorker(
            items=[BOMDownloadItem(part_number=part)],
            mode=MODE_PLM,
            tc_account="vn_pe02",
            tc_auto_standardize=True,
            sap_plant="2200",
            sap_bom_usage="pp01",
            sap_alternative="01",
            sap_default_date=date(2026, 12, 21),
            custom_dates_map={},
            dest_dir=dest,
            model_name="Spica",
            part_model_map={part: "Spica"},
            apply_bolocbom=False,
            auto_route_workspace=False,
            download_iris_second_source=False,
        )

        orig_replace = Path.replace

        def _fail_tmp_replace(self_p: Path, target: Path) -> Path:
            if self_p.name.endswith(".tmp.xlsx"):
                raise PermissionError(errno.EACCES, "Locked by Excel", str(target))
            return orig_replace(self_p, target)

        with patch.object(Path, "replace", _fail_tmp_replace):
            with pytest.raises(PermissionError):
                worker._process_single_tc_part(
                    part=part,
                    tc_client=None,
                    download_scratch=tmp_path / "scratch",
                    tc_user="vn_pe02",
                    tc_pass="vn_pe02",
                    workspace_router=BOMWorkspaceRouter(max_depth=2),
                )

        assert existing_out.read_bytes() == b"EXISTING_TARGET_INTACT"
        assert not (dest / f"PLM_{part}.tmp.xlsx").exists()

    def test_worker_does_not_retry_tc24_on_permission_error(self, tmp_path: Path) -> None:
        dest = tmp_path / "Spica"
        dest.mkdir()
        part = "TVC0LM2520"

        worker = UnifiedBOMDownloadWorker(
            items=[BOMDownloadItem(part_number=part)],
            mode=MODE_PLM,
            tc_account="vn_pe02",
            tc_auto_standardize=True,
            sap_plant="2200",
            sap_bom_usage="pp01",
            sap_alternative="01",
            sap_default_date=date(2026, 12, 21),
            custom_dates_map={},
            dest_dir=dest,
            model_name="Spica",
            part_model_map={part: "Spica"},
            apply_bolocbom=False,
            auto_route_workspace=False,
            download_iris_second_source=False,
        )

        attempts = 0
        logs: List[str] = []
        worker.log_message.connect(logs.append)

        def _raise_perm(**_kwargs: Any) -> Any:
            nonlocal attempts
            attempts += 1
            raise PermissionError(errno.EACCES, "Permission denied", str(dest / f"PLM_{part}.xlsx"))

        with patch.object(worker, "_process_single_tc_part", side_effect=_raise_perm):
            worker.run()

        assert attempts == 1  # Strictly NO second-pass browser retry!
        assert any("Excel" in m for m in logs)
        assert not any("AUTO-RETRY" in m for m in logs)


# =============================================================================
# Round 3B & 3C: Disk-Full Separation & Ghost Model Normalization
# =============================================================================


class TestUpdateDiskFullAndGhostModels:
    def test_safe_archive_extractor_does_not_wrap_enospc_as_security_error(
        self, tmp_path: Path
    ) -> None:
        zip_path = tmp_path / "pkg.mpupdate"
        with zipfile.ZipFile(zip_path, "w") as zf:
            zf.writestr("app.py", "print('hello')")

        extractor = SafeArchiveExtractor()

        def _enospc_open(*args: Any, **kwargs: Any) -> Any:
            if len(args) >= 2 and "w" in str(args[1]):
                raise OSError(errno.ENOSPC, "No space left on device")
            return open(*args, **kwargs)

        with patch("builtins.open", side_effect=_enospc_open):
            with pytest.raises(OSError) as exc_info:
                extractor.extract_all(zip_path, tmp_path / "out")

        assert not isinstance(exc_info.value, UpdateSecurityError)
        assert is_disk_full_error(exc_info.value) is True

    def test_safe_archive_extractor_does_not_wrap_winerror_112_as_security_error(
        self, tmp_path: Path
    ) -> None:
        zip_path = tmp_path / "pkg_win.mpupdate"
        with zipfile.ZipFile(zip_path, "w") as zf:
            zf.writestr("app.py", "print('hello')")

        extractor = SafeArchiveExtractor()
        win_disk_full = OSError("There is not enough space on the disk")
        win_disk_full.winerror = 112

        def _win112_open(*args: Any, **kwargs: Any) -> Any:
            if len(args) >= 2 and "w" in str(args[1]):
                raise win_disk_full
            return open(*args, **kwargs)

        with patch("builtins.open", side_effect=_win112_open):
            with pytest.raises(OSError) as exc_info:
                extractor.extract_all(zip_path, tmp_path / "out_win")

        assert not isinstance(exc_info.value, UpdateSecurityError)
        assert is_disk_full_error(exc_info.value) is True

    def test_app_update_manager_reports_disk_full_instead_of_security_violation(
        self, tmp_path: Path
    ) -> None:
        install_root = tmp_path / "install"
        install_root.mkdir()
        (install_root / "current.json").write_text(
            json.dumps({"active_version": "1.2.8", "entrypoint": "app.py"}),
            encoding="utf-8",
        )

        src_file = tmp_path / "app.py"
        src_file.write_text("print('v1.2.9')", encoding="utf-8")
        manifest = {
            "schema": 1,
            "version": "1.2.9",
            "entrypoint": "app.py",
            "files": {
                "app.py": {
                    "sha256": compute_file_sha256(src_file),
                    "size": src_file.stat().st_size,
                }
            },
        }
        pkg = tmp_path / "update_1.2.9.mpupdate"
        with zipfile.ZipFile(pkg, "w") as zf:
            zf.writestr("manifest.json", json.dumps(manifest))
            zf.write(src_file, "app.py")

        mgr = AppUpdateManager(install_root)
        with patch.object(
            SafeArchiveExtractor,
            "extract_all",
            side_effect=OSError(errno.ENOSPC, "No space left on device"),
        ):
            with pytest.raises(AppUpdateError) as exc_info:
                mgr.install_update_package(pkg)

        msg = str(exc_info.value)
        assert "Security violation" not in msg
        assert str(install_root) in msg
        assert not (install_root / ".staging" / "1.2.9").exists()

    def test_bom_filter_normalizes_whitespace_and_detects_duplicates(
        self, qapp: QApplication, tmp_path: Path
    ) -> None:
        db_path = tmp_path / "test_ssbom.db"
        mgr = BOMFilterManager(base_dir=tmp_path, remote_db_path=db_path)

        # 1. add_rule strips whitespace so ghost models cannot be created
        rid = mgr.add_rule("DLP C CAO", "COVER DLP", "Full_name")
        assert rid > 0
        with sqlite3.connect(db_path) as conn:
            raw_models = [r[0] for r in conn.execute("SELECT DISTINCT model_name FROM bolocbom_rules;").fetchall()]
        assert "DLPCCAO" in raw_models
        assert "DLP C CAO" not in raw_models

        # 2. Dialog _on_add_model detects duplicate when user types "DLP C CAO"
        dlg = BOMFilterConfigDialog(filter_manager=mgr, initial_model="Virgo")
        try:
            with (
                patch.object(QInputDialog, "getText", return_value=("DLP C CAO", True)),
                patch.object(QMessageBox, "information") as m_info,
            ):
                dlg._on_add_model()
                assert m_info.call_count == 1
                assert "DLPCCAO" in str(m_info.call_args)

            # Still only 1 rule under DLPCCAO (no ghost seed added)
            assert len(mgr.get_rules_for_model("DLPCCAO")) == 1
        finally:
            dlg.close()
            dlg.deleteLater()
            qapp.processEvents()

    def test_ghost_model_cleanup_helper_is_dry_run_by_default_and_safe(
        self, tmp_path: Path
    ) -> None:
        db_path = tmp_path / "ghost_test.db"
        mgr = BOMFilterManager(base_dir=tmp_path, remote_db_path=db_path)

        # Inject 1 ghost duplicate ('DLP C CAO' when 'DLPCCAO' already exists),
        # 1 standalone spaced placeholder ('LSU MONO' with NO canonical 'LSUMONO' yet),
        # and 1 legitimate spaced model with 2 rules.
        with sqlite3.connect(db_path) as conn:
            conn.execute(
                "INSERT INTO bolocbom_rules (model_name, item_name, match_mode) VALUES ('DLPCCAO', 'PWB DLP C ASSY', 'Full_name');"
            )
            conn.execute(
                "INSERT INTO bolocbom_rules (model_name, item_name, match_mode) VALUES ('DLP C CAO', 'BOTTLE WASTE', 'Full_name');"
            )
            conn.execute(
                "INSERT INTO bolocbom_rules (model_name, item_name, match_mode) VALUES ('LSU MONO', 'BOTTLE WASTE', 'Full_name');"
            )
            conn.execute(
                "INSERT INTO bolocbom_rules (model_name, item_name, match_mode) VALUES ('Real Model', 'BOTTLE WASTE', 'Full_name');"
            )
            conn.execute(
                "INSERT INTO bolocbom_rules (model_name, item_name, match_mode) VALUES ('Real Model', 'COVER FRONT', 'Full_name');"
            )
            conn.commit()
        mgr._safe_backup_db(db_path, mgr.local_cache_path)

        # Dry-run finds only the true ghost duplicate ('DLP C CAO'), NOT standalone 'LSU MONO'
        preview = mgr.find_or_cleanup_ghost_models()
        assert preview["dry_run"] is True
        assert set(preview["candidates"]) == {"DLP C CAO"}
        assert preview["deleted"] == []

        # Explicit cleanup deletes only 'DLP C CAO', preserving 'DLPCCAO', standalone 'LSU MONO', and 'Real Model'
        cleaned = mgr.find_or_cleanup_ghost_models(dry_run=False)
        assert cleaned["dry_run"] is False
        assert set(cleaned["deleted"]) == {"DLP C CAO"}
        assert len(mgr.get_rules_for_model("Real Model")) == 2
        with sqlite3.connect(db_path) as conn:
            remaining = {r[0] for r in conn.execute("SELECT DISTINCT model_name FROM bolocbom_rules;").fetchall()}
        assert "DLP C CAO" not in remaining
        assert "DLPCCAO" in remaining
        assert "LSU MONO" in remaining
        assert "Real Model" in remaining

    def test_update_worker_preserves_localized_disk_full_message_and_skips_full_fallback(
        self, qapp: QApplication, tmp_path: Path
    ) -> None:
        from src.gui.update_dialog import UpdateWorker

        install_root = tmp_path / "VeryLongFolderName_AppData_Local_SSBOM_Manager_InstallRoot"
        mock_delivery = MagicMock()
        mock_delivery.download_package.return_value = tmp_path / "pkg.mpdelta"
        mock_mgr = MagicMock()
        mock_mgr.install_root = install_root

        # Test explicit __cause__ chain from AppUpdateManager
        enospc = OSError(errno.ENOSPC, "No space left on device")
        app_err = AppUpdateError(t("update_dialog.err_disk_full", path=str(install_root)))
        app_err.__cause__ = enospc
        mock_mgr.install_update_package.side_effect = app_err

        mock_cand = MagicMock(is_delta=True, fallback_package_name="full.mpupdate", version="1.2.9")
        worker = UpdateWorker(mock_delivery, mock_mgr, mock_cand)
        results: list[tuple[bool, str]] = []
        worker.finished_signal.connect(lambda ok, msg: results.append((ok, msg)))
        worker.run()

        assert len(results) == 1
        ok, msg = results[0]
        assert ok is False
        assert "ERR_APPUPDATEERROR" not in msg
        assert str(install_root) in msg
        assert msg == t("update_dialog.err_disk_full", path=str(install_root))
        mock_delivery.download_fallback_package.assert_not_called()

    def test_is_disk_full_error_follows_implicit_context_chain(self) -> None:
        enospc = OSError(errno.ENOSPC, "No space left on device")
        wrapped = AppUpdateError("wrapped without explicit from")
        wrapped.__context__ = enospc
        assert is_disk_full_error(wrapped) is True

    def test_worker_partial_match_batch_does_not_leak_dest_dir_virgo_to_unknown_part(
        self, tmp_path: Path
    ) -> None:
        dest = tmp_path / "Virgo"
        spica_part = "110C0L2US0"
        unknown_part = "ZZZ9999999"
        _write_raw_spica_unit_24col(
            dest / "backup_before_spica_filter" / f"PLM_{spica_part}.xlsx",
            part_code=spica_part,
        )
        _write_raw_spica_unit_24col(
            dest / "backup_before_raw_filter" / f"PLM_{unknown_part}.xlsx",
            part_code=unknown_part,
        )

        worker = UnifiedBOMDownloadWorker(
            items=[BOMDownloadItem(part_number=spica_part), BOMDownloadItem(part_number=unknown_part)],
            mode=MODE_PLM,
            tc_account="vn_pe02",
            tc_auto_standardize=True,
            sap_plant="2200",
            sap_bom_usage="pp01",
            sap_alternative="01",
            sap_default_date=date(2026, 12, 21),
            custom_dates_map={},
            dest_dir=dest,
            model_name="",
            part_model_map={spica_part: "Spica"},
            apply_bolocbom=True,
            auto_route_workspace=False,
            download_iris_second_source=False,
            explicit_model_selected=False,
        )

        pruned_calls: list[tuple[str, str]] = []

        def _spy_prune(
            self_pruner: Any,
            *,
            input_path: Path,
            output_path: Path,
            model_name: str,
            create_backup: bool = False,
        ) -> dict[str, Any]:
            pruned_calls.append((input_path.name, model_name))
            return {"rules_count": 1, "final_rows": 8}

        with patch("src.core.model_pruner.ModelPruner.prune_file", _spy_prune):
            worker.run()

        assert pruned_calls == [(f"PLM_{spica_part}.xlsx", "Spica")]
        assert (dest / f"PLM_{unknown_part}.xlsx").is_file()
        assert not (dest / "backup_before_virgo_filter").exists()

    def test_auto_detect_model_from_path_prefers_closer_folder_and_ignores_os_username(self) -> None:
        from src.core.model_pruner import auto_detect_model_from_path

        known = ["Virgo", "Spica", "Leo", "Iris2024"]
        assert auto_detect_model_from_path(r"D:\Virgo\FK Spica\PMT\ZZZ9999999", known_models=known) == "Spica"
        assert auto_detect_model_from_path(r"D:\Virgo\Spica\PLM_Spica.xlsx", known_models=known) == "Spica"
        assert auto_detect_model_from_path(r"C:\Users\leo_nguyen\Desktop\ZZZ9999999", known_models=known) is None
        assert auto_detect_model_from_path(r"C:\Users\leo\Downloads\ZZZ9999999", known_models=known) is None
        assert auto_detect_model_from_path(r"C:\Users\leo_nguyen\Desktop\FK Spica\PMT\ZZZ9999999", known_models=known) == "Spica"
        assert auto_detect_model_from_path(r"C:\Users\leo_nguyen\Desktop\Leo\ZZZ9999999", known_models=known) == "Leo"

    def test_freshly_launched_saplogon_is_not_killed_during_slow_boot(self) -> None:
        state = {"running": False, "launched": 0, "terminated": 0, "calls": 0}
        mock_app = MagicMock()
        mock_gui = MagicMock()
        mock_gui.GetScriptingEngine.return_value = mock_app

        mock_com = MagicMock()

        def _get_object(_name: str) -> Any:
            state["calls"] += 1
            if state["calls"] >= 3:
                return mock_gui
            raise Exception("SAPGUI still booting")

        mock_com.GetObject.side_effect = _get_object

        def _launch(_p: str) -> None:
            state["launched"] += 1
            state["running"] = True

        mgr = SAPConnectionManager(
            com_provider=mock_com,
            process_checker=lambda: state["running"],
            process_launcher=_launch,
        )
        with (
            patch.object(
                mgr,
                "_terminate_saplogon_processes",
                side_effect=lambda: state.__setitem__("terminated", state["terminated"] + 1) or 1,
            ),
            patch("src.automation.sap.connection.time.sleep", return_value=None),
            patch(
                "src.automation.sap.connection.time.time",
                side_effect=[0.0, 0.1, 8.5, 9.0, 9.5, 10.0],
            ),
        ):
            mgr.ensure_saplogon_running(timeout_sec=30.0, allow_zombie_restart=True)

        assert mgr.app is mock_app
        assert state["launched"] == 1
        assert state["terminated"] == 0
