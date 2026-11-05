"""Unit & integration tests for Production Error-Log Root-Cause Fixes & Smart BOM Workspace Auto-Routing."""

from __future__ import annotations

import json
import os
import time
from datetime import date
from pathlib import Path
from typing import Any

import openpyxl
import pytest
from PyQt6.QtWidgets import QApplication, QMessageBox

from src.automation.tc2412.standardizer import (
    InvalidPLMExportColumnsError,
    is_valid_raw_plm_excel,
    standardize_plm_file,
)
from src.core.error_telemetry import _is_test_or_telemetry_disabled, upload_diagnostic_report
from src.core.model_pruner import ModelPruner
from src.gui.leader_view import LeaderWorkspaceView
from src.gui.plm_download_dialog import (
    MODE_PLM,
    BOMDownloadItem,
    UnifiedBOMDownloadWorker,
    scan_bom_directory,
)
from src.services.bom_workspace_router import (
    BOMWorkspaceRouter,
    classify_bom_source_file,
    extract_part_code_from_text,
    pick_latest_file,
)
from src.services.machine_dict_service import MachineDictService
from src.ui.i18n import get_i18n, sanitize_error_for_user


@pytest.fixture
def qapp() -> QApplication:
    app = QApplication.instance()
    if app is None:
        app = QApplication([])
    return app


def _write_raw_tc24_workbook(path: Path, *, include_item_name: bool = True, rows: int = 12) -> Path:
    """Create a synthetic raw TC24 workbook with or without Item Name / Parts Text column."""
    wb = openpyxl.Workbook()
    ws = wb.active
    if include_item_name:
        headers = ["Level", "ID", "Revision", "Item Name", "Quantity", "Unit", "Find No.", "Object Type"]
    else:
        headers = ["Level", "ID", "Revision", "Quantity", "Unit", "Find No.", "Object Type"]
    ws.append(headers)

    for idx in range(rows):
        lvl = 0 if idx == 0 else 1
        part_id = "1102YJ3NL0" if idx == 0 else f"302YJ940{idx:02d}"
        if include_item_name:
            ws.append([lvl, part_id, "001", f"COVER PART {idx}", 1, "EA", (idx + 1) * 10, "KD4_MechPartRevision"])
        else:
            ws.append([lvl, part_id, "001", 1, "EA", (idx + 1) * 10, "KD4_MechPartRevision"])

    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)
    wb.close()
    return path


def _inject_tc24_a1_dimension_tag(xlsx_path: Path) -> Path:
    """Replicate Siemens Teamcenter 2412's `<dimension ref="A1"/>` XML quirk inside worksheet XML."""
    import re
    import zipfile

    tmp_zip = xlsx_path.with_suffix(".a1tmp.xlsx")
    with zipfile.ZipFile(xlsx_path, "r") as zin, zipfile.ZipFile(tmp_zip, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename.startswith("xl/worksheets/sheet") and item.filename.endswith(".xml"):
                xml_txt = data.decode("utf-8")
                xml_txt = re.sub(r'<dimension\s+ref="[^"]+"\s*/>', '<dimension ref="A1"/>', xml_txt)
                data = xml_txt.encode("utf-8")
            zout.writestr(item, data)
    tmp_zip.replace(xlsx_path)
    return xlsx_path


class TestP0StandardizerFailClosedValidation:
    """[P0] Verify corrupt TC24 exports missing KTCT_Trong / Parts Text are rejected before polluting cache."""

    def test_valid_raw_plm_passes_and_standardizes(self, tmp_path: Path) -> None:
        raw_ok = _write_raw_tc24_workbook(tmp_path / "raw_ok.xlsx", include_item_name=True, rows=12)
        out_ok = tmp_path / "out_ok.xlsx"

        assert is_valid_raw_plm_excel(raw_ok) is True
        orig, final = standardize_plm_file(raw_ok, out_ok, prune_electrical=True, validate_item_names=True)
        assert orig == 13
        assert final == 13
        assert out_ok.exists()
        assert is_valid_raw_plm_excel(out_ok) is True

    def test_tc24_24col_ktct_trong_with_a1_dimension_and_macro_convert_passes(self, tmp_path: Path) -> None:
        """Regression v1.1.6: Real TC24 exports write `<dimension ref="A1"/>` and `.xlsm` macro wrapper."""
        from src.gui.plm_download_dialog import convert_to_pure_xlsx

        raw_24 = tmp_path / "PLM_110C103NL0_raw.xlsm"
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "110C103NL0"
        ws.append([
            "Level", "Level", "Item Type", "Name", "1st parts", "Quantity", "2nd BOM Flag",
            "Parts Text", "Notice No", "Revision", "Release Status", "Unit Of Measure",
            "Date Released", "Is Variant Item", "Assembly Indicator", "Parts Text",
            "Element Effectivities", "Occurrence Name", "Finish Type", "Safety Part",
            "Multibody", "Spare Part", "Technology Intent", "TCUID",
        ])
        ws.append([
            "0", 0, "Parts", "110C103NL0", None, None, None,
            "POLARIS NEXT MFP 220-240V NL", None, "01", "Released", None,
            "05-Nov-2026 17:30:00", "False", "Fixed Assembly", None,
            None, None, "None", "False", "False", "True", "In-house Design", "uid0",
        ])
        ws.append([
            "1", 1, "Parts", "3VC10P0010", None, "1.000", "False",
            "SET ASSY ELEMENTS NL", "N00140001", "01", "Released", "Piece",
            None, "False", "Fixed Assembly", None,
            None, None, "None", "False", "False", "True", "In-house Design", "uid1",
        ])
        wb.save(raw_24)
        wb.close()

        _inject_tc24_a1_dimension_tag(raw_24)
        pure_xlsx = tmp_path / "PLM_110C103NL0.pure.xlsx"
        assert convert_to_pure_xlsx(raw_24, pure_xlsx) is True

        assert is_valid_raw_plm_excel(pure_xlsx) is True
        out_std = tmp_path / "PLM_110C103NL0.xlsx"
        orig, final = standardize_plm_file(pure_xlsx, out_std, prune_electrical=True, validate_item_names=True)
        assert orig == 3
        assert final == 3
        assert is_valid_raw_plm_excel(out_std) is True

    def test_small_subassembly_bom_302y493170_under_5kb_passes(self, tmp_path: Path) -> None:
        """Regression v1.1.6 (PC0851): Sub-assembly/part BOM `302Y493170` with 1-2 rows & <5KB passes."""
        small_plm = tmp_path / "PLM_302Y493170.pure.xlsx"
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "302Y493170"
        ws.append([
            "Level", "Level", "Item Type", "Revision Name", "Has Structure", "Quantity",
            "1st parts", "2nd BOM Flag", "Date Released", "Item Revision Project List",
            "Parts Text", "Notice No", "Revision", "Release Status", "TCUID",
        ])
        ws.append([
            "0", 0, "Parts", "302Y493170", "False", None,
            None, None, "05-Nov-2026 17:20", None,
            "GUIDE PAPER FEED", None, "01", "Released", "uid_sub",
        ])
        wb.save(small_plm)
        wb.close()
        _inject_tc24_a1_dimension_tag(small_plm)

        assert is_valid_raw_plm_excel(small_plm) is True
        out_std = tmp_path / "PLM_302Y493170.xlsx"
        orig, final = standardize_plm_file(small_plm, out_std, prune_electrical=True, validate_item_names=True)
        assert orig == 2
        assert final == 2
        assert is_valid_raw_plm_excel(out_std) is True

    def test_default_27col_aw_export_with_blank_descriptions_rejected(self, tmp_path: Path) -> None:
        """Corrupt PC0528 case: 27-col default AW export without KTCT_Trong has blank Description on all rows."""
        bad_27 = tmp_path / "PLM_bad_27col.xlsx"
        wb = openpyxl.Workbook()
        ws = wb.active
        headers = [
            "Level", "ID", "Revision", "Revision Name", "Description", "Object Type", "Unit", "Quantity",
        ] + [f"Col_{i}" for i in range(9, 28)]
        headers[14] = "Assembly Indicator"
        headers[25] = "Release Status"
        ws.append(headers)
        for idx in range(12):
            row = [0 if idx == 0 else 1, f"ID{idx}", "01", f"302YJ00{idx:02d}", None, "Parts", "EA", 1] + [None] * 19
            ws.append(row)
        wb.save(bad_27)
        wb.close()
        _inject_tc24_a1_dimension_tag(bad_27)

        assert is_valid_raw_plm_excel(bad_27) is False
        out_bad = tmp_path / "PLM_bad_27col_out.xlsx"
        with pytest.raises(InvalidPLMExportColumnsError):
            standardize_plm_file(bad_27, out_bad, prune_electrical=True, validate_item_names=True)

    def test_missing_item_name_column_rejected_fail_closed(self, tmp_path: Path) -> None:
        raw_bad = _write_raw_tc24_workbook(tmp_path / "raw_missing_name.xlsx", include_item_name=False, rows=15)
        out_bad = tmp_path / "out_bad.xlsx"

        assert is_valid_raw_plm_excel(raw_bad) is False
        with pytest.raises(InvalidPLMExportColumnsError):
            standardize_plm_file(raw_bad, out_bad, prune_electrical=True, validate_item_names=True)
        assert not out_bad.exists()


class TestP1ModelPrunerAndKeystrokeHygiene:
    """[P1] Verify model normalization rejects 1-char prefixes and UI combo ignores unconfirmed keystrokes."""

    def test_normalize_model_name_rejects_short_prefixes(self) -> None:
        assert ModelPruner.normalize_model_name("V") is None
        assert ModelPruner.normalize_model_name("L") is None
        assert ModelPruner.normalize_model_name("Vir") is None
        assert ModelPruner.normalize_model_name("_") is None

        # Legitimate variants still normalize accurately
        assert ModelPruner.normalize_model_name("Libra235ppm") == "Libra2"
        assert ModelPruner.normalize_model_name("Sirius2(21ppm)") == "Sirius2"
        assert ModelPruner.normalize_model_name("Polaris Next") == "Polaris"
        assert ModelPruner.normalize_model_name("Virgo") == "Virgo"

    def test_typing_intermediate_keystrokes_does_not_pollute_settings_json(
        self,
        qapp: QApplication,
        tmp_path: Path,
        monkeypatch: pytest.MonkeyPatch,
    ) -> None:
        monkeypatch.setattr(QMessageBox, "information", lambda *a, **k: None)
        settings_file = tmp_path / "config" / "settings.json"
        monkeypatch.setattr(
            MachineDictService,
            "_get_local_settings_path",
            lambda self: settings_file,
        )

        view = LeaderWorkspaceView(base_dir=tmp_path)
        step1 = view.step1_widget
        step1.dict_service.excel_path = tmp_path / "isolated_dict.xlsx"

        # Simulate user typing "Crux2026" character-by-character before pressing Enter
        for partial in ("C", "Cr", "Cru", "Crux", "Crux2", "Crux20", "Crux202", "Crux2026"):
            step1.model_combo.setEditText(partial)

        if settings_file.exists():
            cfg = json.loads(settings_file.read_text(encoding="utf-8"))
            proj_keys = set(cfg.get("project_configs", {}).keys())
            for partial in ("C", "Cr", "Cru", "Crux", "Crux2", "Crux20", "Crux202", "Crux2026"):
                assert partial not in proj_keys

        # Now user confirms via Enter -> _register_new_model("Crux2026")
        step1._register_new_model("Crux2026")
        step1._add_machine_row(code="1109CX3NL0", model_name="Crux2026")

        cfg_after = json.loads(settings_file.read_text(encoding="utf-8"))
        proj_keys_after = set(cfg_after.get("project_configs", {}).keys())
        assert "Crux2026" in proj_keys_after
        for partial in ("C", "Cr", "Cru", "Crux", "Crux2", "Crux20", "Crux202"):
            assert partial not in proj_keys_after

    def test_machine_dict_service_filters_legacy_staircase_prefixes(
        self,
        tmp_path: Path,
        monkeypatch: pytest.MonkeyPatch,
    ) -> None:
        settings_file = tmp_path / "config" / "settings.json"
        settings_file.parent.mkdir(parents=True, exist_ok=True)
        settings_file.write_text(
            json.dumps(
                {
                    "custom_models": ["Libra235ppm"],
                    "project_configs": {
                        "V": {},
                        "Vi": {},
                        "Vir": {},
                        "Virg": {},
                        "Virgo": {},
                        "Virgo_": {},
                        "L": {},
                        "Li": {},
                        "Libra235pp": {},
                        "Libra235ppm": {},
                        "DLPYfile:///D:/Setup/Desktop/3V2XFM.xlsm": {},
                    },
                }
            ),
            encoding="utf-8",
        )
        monkeypatch.setattr(
            MachineDictService,
            "_get_local_settings_path",
            lambda self: settings_file,
        )
        svc = MachineDictService(excel_path=tmp_path / "missing.xlsx")
        names = svc.get_model_names()
        assert "Libra235ppm" in names
        for junk in ("V", "Vi", "Vir", "Virg", "Virgo_", "L", "Li", "Libra235pp"):
            assert junk not in names
        assert not any("file://" in n for n in names)


class TestP1WorkerSessionReuseRetryAndFailFast:
    """[P1] Verify TC24 worker reuses one session, auto-retries transient failures, and fails fast on bad login."""

    def test_tc24_worker_reuses_session_and_recovers_via_retry_pass(
        self,
        tmp_path: Path,
        monkeypatch: pytest.MonkeyPatch,
    ) -> None:
        dest_dir = tmp_path / "Polaris"
        stage_month_dir = dest_dir / "DMT" / "2026.11"
        parts = ["T102YJ3NL0", "T102YK3NL0", "T102YL3NL0"]
        for p in parts:
            mdir = stage_month_dir / p
            mdir.mkdir(parents=True, exist_ok=True)
            (mdir / f"Son_mecha1_{p}.xlsm").write_text("CTTT_PACKAGE", encoding="utf-8")

        login_calls: list[str] = []
        close_calls: list[int] = []
        attempt_counter: dict[str, int] = {}

        worker = UnifiedBOMDownloadWorker(
            items=[BOMDownloadItem(part_number=p) for p in parts],
            mode=MODE_PLM,
            tc_account="vn_pe02",
            tc_auto_standardize=True,
            sap_plant="2200",
            sap_bom_usage="pp01",
            sap_alternative="01",
            sap_default_date=date(2026, 11, 5),
            custom_dates_map={},
            dest_dir=dest_dir,
            model_name="Polaris",
            apply_bolocbom=False,
        )

        class DummyClient:
            def __init__(self) -> None:
                login_calls.append("login")

            def close(self) -> None:
                close_calls.append(1)

        def fake_process_single_tc_part(
            part: str,
            tc_client: Any,
            download_scratch: Path,
            tc_user: str,
            tc_pass: str,
            workspace_router: BOMWorkspaceRouter,
        ) -> Any:
            if tc_client is None:
                tc_client = DummyClient()
            attempt_counter[part] = attempt_counter.get(part, 0) + 1
            # Simulate transient InvalidSessionIdException on Pass 1 for the 2nd item
            if part == "T102YK3NL0" and attempt_counter[part] == 1:
                raise RuntimeError("InvalidSessionIdException: Message: invalid session id")

            out = dest_dir / f"PLM_{part}.xlsx"
            _write_raw_tc24_workbook(out, include_item_name=True, rows=12)
            worker._route_downloaded_file(workspace_router, out, part, "PLM")
            return tc_client

        monkeypatch.setattr(worker, "_process_single_tc_part", fake_process_single_tc_part)

        outcomes: list[tuple[bool, str]] = []
        worker.finished.connect(lambda ok, msg: outcomes.append((ok, msg)))
        worker.run()

        assert len(outcomes) == 1
        assert outcomes[0][0] is True
        # Part 2 failed on Pass 1 with dead browser session, then succeeded on Retry Pass!
        assert attempt_counter == {"T102YJ3NL0": 1, "T102YK3NL0": 2, "T102YL3NL0": 1}
        # All 3 files routed automatically into <Model>/DMT/2026.11/<PartCode>/ and removed from outer root
        for p in parts:
            assert (stage_month_dir / p / f"PLM_{p}.xlsx").exists()
            assert not (dest_dir / f"PLM_{p}.xlsx").exists()

    def test_tc24_worker_aborts_after_two_consecutive_login_failures(
        self,
        tmp_path: Path,
        monkeypatch: pytest.MonkeyPatch,
    ) -> None:
        dest_dir = tmp_path / "Virgo"
        parts = ["110C113NL0", "110C123NL0", "110C133NL0", "110C143NL0"]
        worker = UnifiedBOMDownloadWorker(
            items=[BOMDownloadItem(part_number=p) for p in parts],
            mode=MODE_PLM,
            tc_account="vn_pe02",
            tc_auto_standardize=True,
            sap_plant="2200",
            sap_bom_usage="pp01",
            sap_alternative="01",
            sap_default_date=date(2026, 11, 5),
            custom_dates_map={},
            dest_dir=dest_dir,
            model_name="Virgo",
            apply_bolocbom=False,
        )

        called_parts: list[str] = []

        def fake_login_fail(part: str, **_kwargs: Any) -> Any:
            called_parts.append(part)
            raise RuntimeError("Teamcenter login failed for vn_pe02: Invalid credentials")

        monkeypatch.setattr(worker, "_process_single_tc_part", fake_login_fail)
        outcomes: list[tuple[bool, str]] = []
        worker.finished.connect(lambda ok, msg: outcomes.append((ok, msg)))
        worker.run()

        # Must stop calling TC24 after 2 consecutive login failures instead of retrying all 4 parts
        assert called_parts == ["110C113NL0", "110C123NL0"]
        assert outcomes[0][0] is False


class TestP2ErrorClassificationTelemetryAndPackaging:
    """[P2] Verify WebDriver error classification, pytest telemetry guard, and clean settings packaging check."""

    def test_webdriver_invalid_session_maps_to_browser_session_code(self) -> None:
        err = Exception("selenium.common.exceptions.InvalidSessionIdException: Message: invalid session id")
        for lang in ("vi", "ja", "zh"):
            get_i18n().set_language(lang)
            msg = sanitize_error_for_user(err)
            assert "ERR_BROWSER_SESSION" in msg
            assert "ERR_NETWORK" not in msg

        get_i18n().set_language("vi")
        ktct_err = InvalidPLMExportColumnsError("Missing KTCT_Trong preset")
        assert "ERR_TC_PLM" in sanitize_error_for_user(ktct_err)

    def test_pytest_suppresses_remote_unc_telemetry_upload(
        self,
        tmp_path: Path,
        monkeypatch: pytest.MonkeyPatch,
    ) -> None:
        import src.core.crash_handler as ch

        assert _is_test_or_telemetry_disabled() is True
        monkeypatch.setattr(ch, "get_crash_logs_dir", lambda: tmp_path / "local_logs")
        res = upload_diagnostic_report(
            source="unit_test_probe",
            summary="Synthetic test probe",
            error_messages=["Probe error"],
        )
        assert res["uploaded"] is False
        assert Path(res["local_txt_path"]).exists()

    def test_packager_validates_clean_settings_template(self, tmp_path: Path) -> None:
        from scripts.package_app import PackageBuilder

        # Real workspace config/settings.json must pass validation
        repo_root = Path(__file__).resolve().parents[2]
        PackageBuilder(root_dir=repo_root).validate_clean_settings_template()

        # Polluted config/settings.json must fail-closed
        bad_root = tmp_path / "bad_pkg"
        (bad_root / "config").mkdir(parents=True, exist_ok=True)
        (bad_root / "config" / "settings.json").write_text(
            json.dumps({"paths": {"workspace_base_dir": r"C:\Users\tvn183660\AppData\Local\Temp\pytest-of-x"}}),
            encoding="utf-8",
        )
        with pytest.raises(RuntimeError, match="Packaging aborted"):
            PackageBuilder(root_dir=bad_root).validate_clean_settings_template()


class TestPart4SmartProductionBOMWorkspaceRouter:
    """[Part 4] Verify multi-level workspace routing, delta additions, ECN archive-and-update, and loose sync."""

    def test_helpers_extract_and_classify_accurately(self) -> None:
        assert extract_part_code_from_text("PLM_1102YJ3NL0.xlsx") == "1102YJ3NL0"
        assert extract_part_code_from_text("R3_T10C103US0_20261105.xls") == "T10C103US0"
        assert classify_bom_source_file(Path("PLM_1102YJ3NL0.xlsx")) == ("1102YJ3NL0", "PLM")
        assert classify_bom_source_file(Path("R3_1102YJ3NL0_20261105.xls")) == ("1102YJ3NL0", "R3")
        assert classify_bom_source_file(Path("BOM_1102YJ3NL0.xlsx")) == (None, None)
        assert classify_bom_source_file(Path("Son_mecha1.xlsm")) == (None, None)

    def test_pick_latest_file_always_prefers_newest_mtime(self, tmp_path: Path) -> None:
        old_r3 = tmp_path / "R3_1102YJ3NL0_20261001.xls"
        new_r3 = tmp_path / "R3_1102YJ3NL0_20261105.xls"
        old_r3.write_text("OLD", encoding="utf-8")
        new_r3.write_text("NEW", encoding="utf-8")
        now = time.time()
        os.utime(old_r3, (now - 3600, now - 3600))
        os.utime(new_r3, (now, now))

        chosen = pick_latest_file([new_r3, old_r3])
        assert chosen == new_r3

    def test_rule_a1_a2_a3_initial_route_unmatched_and_midproject_ecn_update(
        self,
        tmp_path: Path,
    ) -> None:
        """Verify Rules A1 (clean outer), A2 (keep unmatched at root), and A3 (archive old + flag BOM update)."""
        model_root = tmp_path / "Virgo"
        mach_active = model_root / "MP" / "2026.11" / "1102YJ3NL0"
        mach_active.mkdir(parents=True, exist_ok=True)
        (mach_active / "Son_mecha1.xlsm").write_text("ENGINEER_CTTT", encoding="utf-8")

        router = BOMWorkspaceRouter(max_depth=4)

        # 1. Rule A1: Route initial PLM & R3 from model_root into <Model>/MP/2026.11/1102YJ3NL0/
        outer_plm = model_root / "PLM_1102YJ3NL0.xlsx"
        outer_r3_v1 = model_root / "R3_1102YJ3NL0_20261101.xls"
        outer_plm.write_text("PLM_V1", encoding="utf-8")
        outer_r3_v1.write_text("R3_V1", encoding="utf-8")

        act_plm = router.route_file(outer_plm, workspace_roots=[model_root], remove_outer_source=True)
        act_r3_v1 = router.route_file(outer_r3_v1, workspace_roots=[model_root], remove_outer_source=True)

        assert act_plm.status == "routed"
        assert act_r3_v1.status == "routed"
        assert not outer_plm.exists()
        assert not outer_r3_v1.exists()
        assert (mach_active / "PLM_1102YJ3NL0.xlsx").read_text(encoding="utf-8") == "PLM_V1"
        assert (mach_active / "R3_1102YJ3NL0_20261101.xls").read_text(encoding="utf-8") == "R3_V1"
        assert act_r3_v1.needs_bom_inheritance_update is False

        # 2. Rule A2: Part 1109ZZ3NL0 has NO machine folder yet -> keep in model_root, do NOT mkdir!
        uncreated_plm = model_root / "PLM_1109ZZ3NL0.xlsx"
        uncreated_plm.write_text("PLM_UNCREATED", encoding="utf-8")
        act_unmatched = router.route_file(uncreated_plm, workspace_roots=[model_root], remove_outer_source=True)

        assert act_unmatched.status == "unmatched"
        assert uncreated_plm.exists()
        assert not (model_root / "1109ZZ3NL0").exists()

        # 3. Rule A3: Simulate reconciled BOM_1102YJ3NL0.xlsx already exists, then ECN updates both PLM & R3!
        bom_out = mach_active / "BOM_1102YJ3NL0.xlsx"
        bom_out.write_text("RECONCILED_WITH_EXPLANATIONS", encoding="utf-8")

        outer_plm_v2 = model_root / "PLM_1102YJ3NL0.xlsx"
        outer_r3_v2 = model_root / "R3_1102YJ3NL0_20261105.xls"
        outer_plm_v2.write_text("PLM_V2_ECN", encoding="utf-8")
        outer_r3_v2.write_text("R3_V2_ECN", encoding="utf-8")

        act_plm_v2 = router.route_file(outer_plm_v2, workspace_roots=[model_root], remove_outer_source=True)
        act_r3_v2 = router.route_file(outer_r3_v2, workspace_roots=[model_root], remove_outer_source=True)

        assert act_plm_v2.status == "updated"
        assert act_r3_v2.status == "updated"
        assert act_plm_v2.needs_bom_inheritance_update is True
        assert act_r3_v2.needs_bom_inheritance_update is True
        assert act_r3_v2.existing_bom_output == bom_out

        # Superseded R3_20261101 and PLM_V1 must be archived inside 1102YJ3NL0/capnhat/old/!
        old_archive_dir = mach_active / "capnhat" / "old"
        assert old_archive_dir.is_dir()
        archived_names = [f.name for f in old_archive_dir.iterdir()]
        assert any("R3_1102YJ3NL0_20261101" in n for n in archived_names)
        assert any("PLM_1102YJ3NL0" in n for n in archived_names)

        # Active folder now has ONLY the newest R3 file + newest PLM file + untouched engineer .xlsm + BOM output
        assert not (mach_active / "R3_1102YJ3NL0_20261101.xls").exists()
        assert (mach_active / "R3_1102YJ3NL0_20261105.xls").read_text(encoding="utf-8") == "R3_V2_ECN"
        assert (mach_active / "PLM_1102YJ3NL0.xlsx").read_text(encoding="utf-8") == "PLM_V2_ECN"
        assert (mach_active / "Son_mecha1.xlsm").exists()

    def test_delta_part_addition_and_loose_folder_sync(self, tmp_path: Path) -> None:
        """Mid-project delta: 2 complete folders + 2 newly added engineer folders + 1-click loose sync."""
        model_root = tmp_path / "Spica"
        month_dir = model_root / "PP" / "2026.11"

        complete_codes = ["1102YM3NL0", "1102YN3NL0"]
        delta_codes = ["1102YP3NL0", "1102YQ3NL0"]

        for c in complete_codes:
            d = month_dir / c
            d.mkdir(parents=True, exist_ok=True)
            (d / "EngA.xlsm").write_text("CTTT", encoding="utf-8")
            (d / f"PLM_{c}.xlsx").write_text("PLM", encoding="utf-8")
            (d / f"R3_{c}_20261101.xls").write_text("R3", encoding="utf-8")

        for c in delta_codes:
            d = month_dir / c
            d.mkdir(parents=True, exist_ok=True)
            (d / "EngB.xlsm").write_text("CTTT_NEW_DELTA", encoding="utf-8")

        # scan_bom_directory from top-level model_root must discover all 4 multi-level folders
        scanned = scan_bom_directory(model_root)
        by_part = {s.part_number: s for s in scanned}
        assert set(by_part.keys()) == set(complete_codes + delta_codes)
        for c in complete_codes:
            assert by_part[c].is_complete is True
            assert by_part[c].needs_both is False
        for c in delta_codes:
            assert by_part[c].needs_both is True
            assert by_part[c].is_incomplete is True

        # Now user drops 4 loose PLM/R3 files for the 2 delta codes into an external Downloads folder
        loose_downloads = tmp_path / "Downloads_Loose"
        loose_downloads.mkdir(parents=True, exist_ok=True)
        for c in delta_codes:
            (loose_downloads / f"PLM_{c}.xlsx").write_text(f"PLM_{c}", encoding="utf-8")
            (loose_downloads / f"R3_{c}_20261105.xls").write_text(f"R3_{c}", encoding="utf-8")

        summary = BOMWorkspaceRouter(max_depth=4).sync_loose_files_in_directory(
            source_dir=loose_downloads,
            workspace_roots=[model_root],
            remove_outer_source=True,
        )
        assert summary.placed_count == 4
        assert summary.unmatched_count == 0
        for c in delta_codes:
            assert (month_dir / c / f"PLM_{c}.xlsx").exists()
            assert (month_dir / c / f"R3_{c}_20261105.xls").exists()

        # Re-scanning model_root now shows 4/4 complete!
        rescanned = scan_bom_directory(model_root)
        assert all(s.is_complete for s in rescanned)
