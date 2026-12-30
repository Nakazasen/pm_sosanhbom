"""Unit tests for TC24 backup-cache bypass option and v1.2.7 release alignment.

Covers:
- Default backwards-compatible `bypass_backup_cache=False` on `UnifiedBOMDownloadWorker`
- Skipping `backup_before_<model>_filter` and cross-model `backup_before_*_filter` caches
- Fail-safe preservation of existing backup when fresh TC24 download fails
- Skipping `backup_before_second_source_filter` disk cache while preserving intra-run memory cache
- Clearing `_second_source_mem_cache` across separate worker runs
- Non-file path entries matching `backup_before_*_filter`
- SAP-only mode does not emit TC24 bypass banner log
- UI checkbox default, `chk_standardize` independence, `_set_ui_busy`, worker propagation, and trilingual `retranslate_ui`
- Version bump parity across `release.json`, `scripts/package_app.py`, and `installer/SSBOM_Manager.iss`
"""

from __future__ import annotations

from datetime import date
import json
import os
from pathlib import Path
import re
import shutil
from typing import List
from unittest.mock import MagicMock, patch
import zipfile

import openpyxl
import pytest

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from PyQt6.QtWidgets import QApplication

from src.automation.tc2412.second_source import ResolvedSecondSourceUnit
from src.automation.tc2412.standardizer import InvalidPLMExportColumnsError, is_valid_raw_plm_excel
from src.gui.plm_download_dialog import (
    BOMDownloadItem,
    MODE_BOTH,
    MODE_PLM,
    MODE_SAP,
    PLMDownloadDialog,
    UnifiedBOMDownloadWorker,
)
from src.ui.i18n import get_i18n, t
from src.services.bom_workspace_router import BOMWorkspaceRouter


def _write_raw_ktct_24col(path: Path, part_code: str = "T10C183NL1", desc: str = "LEO PRT MACHINE") -> Path:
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
        [0, 0, "Parts", part_code, None, None, None, desc, None, "01", "Released"] + [None] * 12 + ["u0:t0"],
        [1, 1, "Parts", "302XC00100", None, "1.000", "False", "FRAME ASSY", "N1", "01", "Released"] + [None] * 12 + ["u1:t1"],
        [2, 2, "Parts", "302XC00101", None, "2.000", "False", "BRACKET LEFT", "N1", "01", "Released"] + [None] * 12 + ["u2:t2"],
        [2, 2, "Parts", "302XC00102", None, "1.000", "False", "BRACKET RIGHT", "N1", "01", "Released"] + [None] * 12 + ["u3:t3"],
        [2, 2, "Parts", "302XC00103", None, "4.000", "False", "SCREW M3", "N1", "01", "Released"] + [None] * 12 + ["u4:t4"],
        [2, 2, "Parts", "302XC00104", None, "1.000", "False", "COVER TOP", "N1", "01", "Released"] + [None] * 12 + ["u5:t5"],
        [2, 2, "Parts", "302XC00105", None, "1.000", "False", "COVER REAR", "N1", "01", "Released"] + [None] * 12 + ["u6:t6"],
        [2, 2, "Parts", "302XC00106", None, "1.000", "False", "GUIDE PAPER", "N1", "01", "Released"] + [None] * 12 + ["u7:t7"],
        [2, 2, "Parts", "302XC00107", None, "1.000", "False", "SPRING TENSION", "N1", "01", "Released"] + [None] * 12 + ["u8:t8"],
        [2, 2, "Parts", "302XC00108", None, "1.000", "False", "ROLLER FEED", "N1", "01", "Released"] + [None] * 12 + ["u9:t9"],
    ]
    for r in rows:
        ws.append(r)
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)
    wb.close()
    return path


def _write_raw_unit_24col(path: Path, mbc_id: str = "MBC_90486102", part_name: str = "GEAR DRUM IDLE") -> Path:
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
        [0, 0, "Parts", mbc_id, None, None, None, "DRUM(H) UNIT", None, "01", "Released"] + [None] * 12 + ["ub0"],
        [1, 1, "Parts", "3V2K914A10", None, "2.000", "False", part_name, "N2", "01", "Released"] + [None] * 12 + ["ub1"],
        [1, 1, "Parts", "302ND11061", None, "1.000", "False", "SHAFT DRUM", "N2", "01", "Released"] + [None] * 12 + ["ub2"],
    ]
    for r in rows:
        ws.append(r)
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)
    wb.close()
    return path


def _make_worker(dest: Path, part: str = "T10C183NL1", model: str = "LeoPRT", **overrides) -> UnifiedBOMDownloadWorker:
    kwargs = dict(
        items=[BOMDownloadItem(part_number=part)],
        mode=MODE_PLM,
        tc_account="vn_pe02",
        tc_auto_standardize=True,
        sap_plant="2200",
        sap_bom_usage="pp01",
        sap_alternative="01",
        sap_default_date=date(2026, 12, 8),
        custom_dates_map={},
        dest_dir=dest,
        model_name=model,
        part_model_map={part: model},
        apply_bolocbom=False,
        auto_route_workspace=False,
        download_iris_second_source=False,
    )
    kwargs.update(overrides)
    return UnifiedBOMDownloadWorker(**kwargs)


class TestBypassBackupCacheWorker:
    """Verify worker-level cache bypass semantics for main BOM and Second Source units."""

    def test_default_parameter_is_false_and_coerces_bool(self, tmp_path: Path) -> None:
        worker_default = _make_worker(tmp_path)
        assert worker_default.bypass_backup_cache is False

        worker_true = _make_worker(tmp_path, bypass_backup_cache=1)
        assert worker_true.bypass_backup_cache is True

        worker_false = _make_worker(tmp_path, bypass_backup_cache=0)
        assert worker_false.bypass_backup_cache is False

    def test_default_false_reuses_backup_without_touching_tc(self, tmp_path: Path) -> None:
        dest = tmp_path / "LeoPRT"
        bak = _write_raw_ktct_24col(dest / "backup_before_leoprt_filter" / "PLM_T10C183NL1.xlsx")
        worker = _make_worker(dest)
        logs: List[str] = []
        worker.log_message.connect(logs.append)

        with patch.object(worker, "_ensure_tc_client") as m_tc:
            worker.run()
            assert m_tc.call_count == 0

        assert (dest / "PLM_T10C183NL1.xlsx").is_file()
        assert bak.is_file()
        assert any(t("plm_download.worker_log_tc_found_backup", name="PLM_T10C183NL1.xlsx") in m for m in logs)
        assert not any(t("plm_download.worker_log_tc_bypass_cache_enabled") in m for m in logs)

    def test_bypass_true_skips_model_backup_logs_and_preserves_old_backup_on_tc_failure(self, tmp_path: Path) -> None:
        dest = tmp_path / "LeoPRT"
        bak = _write_raw_ktct_24col(dest / "backup_before_leoprt_filter" / "PLM_T10C183NL1.xlsx")
        original_bytes = bak.read_bytes()

        worker = _make_worker(dest, bypass_backup_cache=True)
        logs: List[str] = []
        worker.log_message.connect(logs.append)

        with patch("src.gui.plm_download_dialog.is_valid_raw_plm_excel") as m_valid, \
             patch.object(
                 worker,
                 "_ensure_tc_client",
                 side_effect=RuntimeError("Teamcenter login failed for vn_pe02: offline"),
             ) as m_tc:
            with pytest.raises(RuntimeError, match="Teamcenter login failed"):
                worker._process_single_tc_part(
                    part="T10C183NL1",
                    tc_client=None,
                    download_scratch=tmp_path / "scratch",
                    tc_user="vn_pe02",
                    tc_pass="vn_pe02",
                    workspace_router=BOMWorkspaceRouter(max_depth=2),
                )
            # Skipped backup is never opened/validated; fresh TC client is requested
            assert m_valid.call_count == 0
            assert m_tc.call_count == 1

        expected_log = t(
            "plm_download.worker_log_tc_bypass_backup",
            name="backup_before_leoprt_filter/PLM_T10C183NL1.xlsx",
        )
        assert expected_log in logs
        # Existing backup remains intact when TC24 download fails
        assert bak.read_bytes() == original_bytes
        assert not (dest / "PLM_T10C183NL1.xlsx").exists()

    def test_bypass_true_skips_cross_model_backup_and_manifest_load(self, tmp_path: Path) -> None:
        dest = tmp_path / "Iris2024"
        legacy_dir = dest / "backup_before_legacy_filter"
        _write_raw_ktct_24col(legacy_dir / "PLM_110C2G2US1.xlsx", part_code="110C2G2US1")
        (legacy_dir / "PLM_110C2G2US1.second_sources.json").write_text("[]", encoding="utf-8")

        worker = _make_worker(
            dest,
            part="110C2G2US1",
            model="Iris2024",
            download_iris_second_source=True,
            bypass_backup_cache=True,
        )
        logs: List[str] = []
        worker.log_message.connect(logs.append)

        with patch("src.gui.plm_download_dialog.load_second_source_manifest") as m_manifest, \
             patch.object(worker, "_ensure_tc_client", side_effect=RuntimeError("offline")) as m_tc:
            with pytest.raises(RuntimeError, match="offline"):
                worker._process_single_tc_part(
                    part="110C2G2US1",
                    tc_client=None,
                    download_scratch=tmp_path / "scratch",
                    tc_user="vn_pe02",
                    tc_pass="vn_pe02",
                    workspace_router=BOMWorkspaceRouter(max_depth=2),
                )
            assert m_manifest.call_count == 0
            assert m_tc.call_count == 1

        assert t(
            "plm_download.worker_log_tc_bypass_backup",
            name="backup_before_legacy_filter/PLM_110C2G2US1.xlsx",
        ) in logs

    def test_bypass_true_without_existing_backup_emits_banner_only(self, tmp_path: Path) -> None:
        dest = tmp_path / "LeoPRT"
        dest.mkdir(parents=True)
        worker = _make_worker(dest, bypass_backup_cache=True)
        logs: List[str] = []
        finished: List[tuple[bool, str]] = []
        worker.log_message.connect(logs.append)
        worker.finished.connect(lambda ok, msg: finished.append((ok, msg)))

        with patch.object(
            worker,
            "_ensure_tc_client",
            side_effect=RuntimeError("Teamcenter login failed for vn_pe02: offline"),
        ):
            worker.run()

        assert t("plm_download.worker_log_tc_bypass_cache_enabled") in logs
        assert not any("backup_before_" in m and "PLM_T10C183NL1.xlsx" in m for m in logs)
        assert finished and finished[0][0] is False

    def test_sap_only_mode_does_not_emit_tc_bypass_banner(self, tmp_path: Path) -> None:
        dest = tmp_path / "LeoPRT"
        worker = _make_worker(dest, mode=MODE_SAP, bypass_backup_cache=True)
        logs: List[str] = []
        worker.log_message.connect(logs.append)

        with patch("src.automation.sap.connection.SAPConnectionManager", side_effect=RuntimeError("no sap")):
            worker.run()

        assert t("plm_download.worker_log_tc_bypass_cache_enabled") not in logs

    def test_non_file_backup_entries_are_safely_ignored(self, tmp_path: Path) -> None:
        dest = tmp_path / "LeoPRT"
        dest.mkdir(parents=True)
        # File matching backup_before_*_filter glob (not a directory)
        (dest / "backup_before_afile_filter").write_text("not a dir", encoding="utf-8")
        # Directory named PLM_T10C183NL1.xlsx (not a file)
        (dest / "backup_before_leoprt_filter" / "PLM_T10C183NL1.xlsx").mkdir(parents=True)

        worker = _make_worker(dest, bypass_backup_cache=False)
        with patch.object(worker, "_ensure_tc_client", side_effect=RuntimeError("reached_tc")) as m_tc:
            with pytest.raises(RuntimeError, match="reached_tc"):
                worker._process_single_tc_part(
                    part="T10C183NL1",
                    tc_client=None,
                    download_scratch=tmp_path / "scratch",
                    tc_user="vn_pe02",
                    tc_pass="vn_pe02",
                    workspace_router=BOMWorkspaceRouter(max_depth=2),
                )
            assert m_tc.call_count == 1

    def test_second_source_unit_backup_bypass_and_intrarun_mem_cache(self, tmp_path: Path) -> None:
        dest = tmp_path / "Iris2024"
        sub_bak = dest / "backup_before_second_source_filter" / "PLM_3V2XC58010_MBC_90486102_01.xlsx"
        _write_raw_unit_24col(sub_bak, part_name="STALE GEAR")

        unit = ResolvedSecondSourceUnit(
            parent_part="302XC00223",
            parent_name="P2200 DRUM(H) UNIT PACKING",
            parent_qty=2.0,
            mbc_id="MBC_90486102",
            revision="01",
            sub_part_code="3V2XC58010",
            sub_item_name="DRUM(H) UNIT",
            boloc_model="",
        )

        # Case 1: bypass_backup_cache=False reuses disk cache without downloading
        w_cached = _make_worker(dest, model="Iris2024", bypass_backup_cache=False)
        logs_cached: List[str] = []
        w_cached.log_message.connect(logs_cached.append)
        with patch.object(w_cached, "_ensure_tc_client") as m_tc, \
             patch("src.gui.plm_download_dialog.download_unit_raw_from_tc") as m_dl:
            _, prep_cached = w_cached._prepare_iris_second_source_units(
                [unit], None, tmp_path / "s1", "vn_pe02", "vn_pe02"
            )
            assert m_tc.call_count == 0
            assert m_dl.call_count == 0
        assert any("STALE GEAR" in str(r) for r in prep_cached[0].standalone_rows_14)
        assert t(
            "plm_download.worker_log_2nd_backup_hit",
            sub_part="3V2XC58010",
            name=sub_bak.name,
        ) in logs_cached

        # Case 2: bypass_backup_cache=True skips stale disk backup, downloads fresh, caches in memory for same batch
        w_fresh = _make_worker(dest, model="Iris2024", bypass_backup_cache=True)
        logs_fresh: List[str] = []
        w_fresh.log_message.connect(logs_fresh.append)
        fake_client = MagicMock()

        def _fake_download_unit(**kwargs):
            _write_raw_unit_24col(kwargs["raw_backup_dest"], part_name="FRESH GEAR V2")
            return kwargs["raw_backup_dest"]

        with patch("src.gui.plm_download_dialog.is_valid_raw_plm_excel") as m_valid, \
             patch.object(w_fresh, "_ensure_tc_client", return_value=fake_client) as m_tc, \
             patch("src.gui.plm_download_dialog.download_unit_raw_from_tc", side_effect=_fake_download_unit) as m_dl:
            tc_out, prep_1 = w_fresh._prepare_iris_second_source_units(
                [unit], None, tmp_path / "s2", "vn_pe02", "vn_pe02"
            )
            assert tc_out is fake_client
            assert m_valid.call_count == 0
            assert m_tc.call_count == 1
            assert m_dl.call_count == 1
            assert any("FRESH GEAR V2" in str(r) for r in prep_1[0].standalone_rows_14)
            assert t(
                "plm_download.worker_log_2nd_bypass_backup",
                sub_part="3V2XC58010",
                name=sub_bak.name,
            ) in logs_fresh

            # Second machine in the SAME batch reuses freshly downloaded session memory cache
            _, prep_2 = w_fresh._prepare_iris_second_source_units(
                [unit], tc_out, tmp_path / "s2", "vn_pe02", "vn_pe02"
            )
            assert m_dl.call_count == 1
            assert any("FRESH GEAR V2" in str(r) for r in prep_2[0].standalone_rows_14)
            assert t(
                "plm_download.worker_log_2nd_cache_hit",
                sub_part="3V2XC58010",
                mbc="MBC_90486102/01",
            ) in logs_fresh

        # Re-running _execute_run resets _second_source_mem_cache
        assert ("MBC_90486102", "01") in w_fresh._second_source_mem_cache
        with patch.object(
            w_fresh,
            "_ensure_tc_client",
            side_effect=RuntimeError("Teamcenter login failed for vn_pe02: offline"),
        ):
            w_fresh._execute_run(total_parts=1)
        assert w_fresh._second_source_mem_cache == {}

    def test_second_source_bypass_no_existing_file_omits_bypass_log(self, tmp_path: Path) -> None:
        dest = tmp_path / "Iris2024"
        unit = ResolvedSecondSourceUnit(
            parent_part="302XC00223",
            parent_name="P2200 DRUM(H) UNIT PACKING",
            parent_qty=1.0,
            mbc_id="MBC_90486199",
            revision="02",
            sub_part_code="3V2XC58099",
            sub_item_name="DRUM(H) UNIT",
            boloc_model="",
        )
        worker = _make_worker(dest, model="Iris2024", bypass_backup_cache=True)
        logs: List[str] = []
        worker.log_message.connect(logs.append)

        def _fake_download(**kwargs):
            _write_raw_unit_24col(kwargs["raw_backup_dest"], mbc_id="MBC_90486199", part_name="NEW UNIT")
            return kwargs["raw_backup_dest"]

        with patch.object(worker, "_ensure_tc_client", return_value=MagicMock()), \
             patch("src.gui.plm_download_dialog.download_unit_raw_from_tc", side_effect=_fake_download) as m_dl:
            worker._prepare_iris_second_source_units([unit], None, tmp_path / "s3", "vn_pe02", "vn_pe02")
            assert m_dl.call_count == 1

        assert not any(
            t(
                "plm_download.worker_log_2nd_bypass_backup",
                sub_part="3V2XC58099",
                name="PLM_3V2XC58099_MBC_90486199_02.xlsx",
            ) in m
            for m in logs
        )


class TestBypassBackupCacheDialogUI:
    """Verify PLMDownloadDialog checkbox wiring, independence, busy-lock, and i18n."""

    def test_checkbox_default_independence_busy_and_worker_propagation(
        self, qapp: QApplication, tmp_path: Path
    ) -> None:
        dlg = PLMDownloadDialog(default_dir=tmp_path)
        try:
            assert hasattr(dlg, "chk_bypass_backup_cache")
            assert hasattr(dlg, "lbl_tc_cache")
            assert dlg.chk_bypass_backup_cache.isChecked() is False
            assert dlg.chk_bypass_backup_cache.isEnabled() is True
            assert dlg.chk_bypass_backup_cache.toolTip().strip() != ""

            # Independent of chk_standardize toggling
            dlg.chk_bypass_backup_cache.setChecked(True)
            dlg.chk_standardize.setChecked(False)
            assert dlg.chk_bypass_backup_cache.isEnabled() is True
            assert dlg.chk_bypass_backup_cache.isChecked() is True

            # Busy lock disables/re-enables regardless of chk_standardize
            dlg._set_ui_busy(True)
            assert dlg.chk_bypass_backup_cache.isEnabled() is False
            dlg._set_ui_busy(False)
            assert dlg.chk_bypass_backup_cache.isEnabled() is True

            dlg.chk_standardize.setChecked(True)
            dlg.txt_parts.setPlainText("T10C183NL1")

            with patch("src.gui.rule_set_confirm_dialog.confirm_rule_sets", return_value=True), \
                 patch("src.gui.plm_download_dialog.UnifiedBOMDownloadWorker") as mock_worker_cls, \
                 patch("src.gui.plm_download_dialog.QThread"):
                dlg.chk_bypass_backup_cache.setChecked(False)
                dlg._trigger_download(MODE_PLM)
                _, kw_false = mock_worker_cls.call_args
                assert kw_false["bypass_backup_cache"] is False

                dlg._set_ui_busy(False)
                dlg.chk_bypass_backup_cache.setChecked(True)
                dlg._trigger_download(MODE_PLM)
                _, kw_true = mock_worker_cls.call_args
                assert kw_true["bypass_backup_cache"] is True

                dlg._set_ui_busy(False)
                dlg._trigger_download(MODE_BOTH)
                _, kw_both = mock_worker_cls.call_args
                assert kw_both["mode"] == MODE_BOTH
                assert kw_both["bypass_backup_cache"] is True
        finally:
            dlg.close()
            dlg.deleteLater()
            qapp.processEvents()

    def test_retranslate_ui_updates_bypass_controls_in_vi_ja_zh(
        self, qapp: QApplication, tmp_path: Path
    ) -> None:
        i18n = get_i18n()
        orig_lang = i18n.current_language
        dlg = PLMDownloadDialog(default_dir=tmp_path)
        try:
            seen_labels = set()
            seen_texts = set()
            seen_tooltips = set()
            for lang in ("vi", "ja", "zh"):
                i18n.set_language(lang)
                dlg.retranslate_ui(lang)
                assert dlg.lbl_tc_cache.text() == t("plm_download.lbl_tc_cache")
                assert dlg.chk_bypass_backup_cache.text() == t("plm_download.chk_bypass_backup_cache")
                assert dlg.chk_bypass_backup_cache.toolTip() == t("plm_download.tooltip_bypass_backup_cache")
                seen_labels.add(dlg.lbl_tc_cache.text())
                seen_texts.add(dlg.chk_bypass_backup_cache.text())
                seen_tooltips.add(dlg.chk_bypass_backup_cache.toolTip())
            assert len(seen_labels) == 3
            assert len(seen_texts) == 3
            assert len(seen_tooltips) == 3
        finally:
            i18n.set_language(orig_lang)
            dlg.close()
            dlg.deleteLater()
            qapp.processEvents()


def _attach_roundtrip_xml(xlsx_path: Path, specs: list[tuple[str, str, int, str]]) -> Path:
    """Attach a RoundTripExport customXml/item1.xml entry listing (type, uid, level, item_id)."""
    parts = ['<?xml version="1.0" encoding="UTF-8" standalone="no" ?><RoundTripExport>']
    for otype, uid, lvl, item_id in specs:
        parts.append(
            f'<ObjectData IsPackedRow="false" exportedObject="{uid}" '
            f'isPOMObject="false" level="{lvl}" type="{otype}" uid="{uid}">'
            f'<PropertyData columnName="A" propertyrealName="Level" type="{otype}" uid="{uid}" value=""/>'
            f'<PropertyData columnName="B" propertyrealName="bl_level_starting_0" type="{otype}" uid="{uid}" value="{lvl}"/>'
            f'<PropertyData columnName="D" propertyrealName="bl_item_object_name" type="{otype}" uid="{uid}" value="{item_id}"/>'
            "</ObjectData>"
        )
    parts.append("<startingRow>1</startingRow></RoundTripExport>")
    tmp_zip = xlsx_path.with_suffix(".xmltmp.xlsx")
    with zipfile.ZipFile(xlsx_path, "r") as zin, zipfile.ZipFile(tmp_zip, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            zout.writestr(item, zin.read(item.filename))
        zout.writestr("customXml/item1.xml", "".join(parts).encode("utf-8"))
    tmp_zip.replace(xlsx_path)
    return xlsx_path


def _write_27col_cm0_only_valid_names(path: Path, part_code: str = "T10C183NL1") -> Path:
    """Create a 27-col export whose only non-blank Description rows are Cm0RemovedLine.

    Passes the 200-row sample check in `is_valid_raw_plm_excel` (no XML filtering)
    but fails full `standardize_plm_file(..., validate_item_names=True)`.
    """
    headers = [
        "Level", "ID", "Revision", "Revision Name", "Description", "Reference Designator",
        "Find Number", "Quantity", "Unit Of Measure", "Date Released", "Release Effectivity",
        "Owner", "Group ID", "Last Modifying User", "Assembly Indicator", "Part Required",
        "Is Part Aligned", "Aligned Parts", "Aligned Part Contexts", "Aligned Part Release Status",
        "Design Required", "Is Design Aligned", "Aligned Designs", "Aligned Design Contexts",
        "Aligned Design Release Status", "Release Status", "TCUID",
    ]
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(headers)
    ws.append([0, "CBC_0", "01", part_code, None, None, None, None] + [None] * 18 + ["u0"])
    specs = [("BOMLine", "u0", 0, part_code)]
    for i in range(1, 5):
        ws.append([1, f"CBC_{i}", "01", f"302XC0000{i}", f"REMOVED PART {i}", None, None, "1.000"] + [None] * 18 + [f"u{i}"])
        specs.append(("Cm0RemovedLine", f"u{i}", 1, f"302XC0000{i}"))
    for i in range(5, 11):
        ws.append([1, f"CBC_{i}", "01", f"302XC0000{i}", None, None, None, "1.000"] + [None] * 18 + [f"u{i}"])
        specs.append(("BOMLine", f"u{i}", 1, f"302XC0000{i}"))
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)
    wb.close()
    return _attach_roundtrip_xml(path, specs)


def _write_27col_late_cbc_export(path: Path, part_code: str = "T10C183NL1") -> Path:
    """Create a 27-col export with valid names in rows 2..200 and CBC_ codes in rows 201..400."""
    headers = ["Level", "Name", "Revision", "Revision Name", "Description"] + [f"C{i}" for i in range(6, 28)]
    headers[7] = "Quantity"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(headers)
    ws.append([0, "CBC_000000", "01", part_code, "LEO PRT MACHINE", None, None, None] + [None] * 19)
    for i in range(1, 199):
        ws.append([1, f"CBC_{i:06d}", "01", f"302XC{i:05d}", f"BRACKET PART {i}", None, None, "1.000"] + [None] * 19)
    for i in range(199, 400):
        ws.append([1, f"CBC_{i:06d}", "01", f"302XC{i:05d}", f"CBC_{i:06d} INTERNAL", None, None, "1.000"] + [None] * 19)
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)
    wb.close()
    return path


def _run_mocked_tc_export(worker: UnifiedBOMDownloadWorker, part: str, exported_file: Path, scratch_dir: Path) -> None:
    """Drive `_process_single_tc_part` through the full TC24 export branch using a fake Selenium driver."""
    fake_client = MagicMock()
    fake_driver = fake_client.driver
    fake_driver.find_elements.return_value = []
    export_btn = MagicMock()
    export_btn.text = "Export"
    export_btn.get_attribute.return_value = ""
    panel = MagicMock()
    panel.find_elements.return_value = []
    part_dl_dirs: List[Path] = []

    def _fake_cdp(cmd: str, params: dict) -> None:
        part_dl_dirs.append(Path(params["downloadPath"]))

    def _fake_exec(script: str, *args) -> None:
        if args and args[0] is export_btn and part_dl_dirs:
            shutil.copy2(exported_file, part_dl_dirs[0] / "exported.xlsx")

    fake_driver.execute_cdp_cmd.side_effect = _fake_cdp
    fake_driver.execute_script.side_effect = _fake_exec
    wait_seq = iter([MagicMock(), [], panel, export_btn])
    fake_wait = MagicMock()
    fake_wait.until.side_effect = lambda *a, **k: next(wait_seq)

    with patch.object(worker, "_ensure_tc_client", return_value=fake_client), \
         patch("selenium.webdriver.support.ui.WebDriverWait", return_value=fake_wait), \
         patch("src.automation.tc2412.client.click_tc24_expand_below", return_value=True), \
         patch("src.automation.tc2412.client.safe_trigger_export_to_excel"), \
         patch("src.gui.plm_download_dialog.ensure_ktct_trong_arrangement", return_value=True), \
         patch("src.gui.plm_download_dialog.time.sleep"):
        worker._process_single_tc_part(
            part=part,
            tc_client=None,
            download_scratch=scratch_dir,
            tc_user="vn_pe02",
            tc_pass="vn_pe02",
            workspace_router=BOMWorkspaceRouter(max_depth=2),
        )


class TestBypassBackupCacheFailSafeAndEdgeCases:
    """Verify atomic backup promotion, post-sample validation preservation, and manifest invalidation."""

    @pytest.mark.parametrize("kind", ["cm0_only_valid", "late_cbc", "all_rows_cm0"])
    def test_main_export_failing_full_validation_preserves_existing_backup_output_and_manifest(
        self, tmp_path: Path, kind: str
    ) -> None:
        dest = tmp_path / "LeoPRT"
        bak_dir = dest / "backup_before_leoprt_filter"
        bak = _write_raw_ktct_24col(bak_dir / "PLM_T10C183NL1.xlsx", desc="GOOD OLD BACKUP")
        orig_bak_bytes = bak.read_bytes()
        manifest = bak_dir / "PLM_T10C183NL1.second_sources.json"
        manifest.write_text('{"schema": 2, "complete": true, "units": []}', encoding="utf-8")
        existing_out = dest / "PLM_T10C183NL1.xlsx"
        existing_out.write_bytes(b"EXISTING_VALID_OUTPUT")

        if kind == "cm0_only_valid":
            bad_export = _write_27col_cm0_only_valid_names(tmp_path / "bad_cm0.xlsx")
            assert is_valid_raw_plm_excel(bad_export) is True
        elif kind == "late_cbc":
            bad_export = _write_27col_late_cbc_export(tmp_path / "bad_late_cbc.xlsx")
            assert is_valid_raw_plm_excel(bad_export) is True
        else:
            bad_export = _write_raw_ktct_24col(tmp_path / "bad_all_cm0.xlsx")
            specs = [("Cm0RemovedLine", "u0:t0", 0, "T10C183NL1")] + [
                ("Cm0RemovedLine", f"u{i}:t{i}", 1 if i == 1 else 2, f"302XC0010{i - 1}")
                for i in range(1, 10)
            ]
            _attach_roundtrip_xml(bad_export, specs)
            assert is_valid_raw_plm_excel(bad_export) is True

        worker = _make_worker(dest, bypass_backup_cache=True)
        with pytest.raises(InvalidPLMExportColumnsError):
            _run_mocked_tc_export(worker, "T10C183NL1", bad_export, tmp_path / "scratch")

        assert bak.read_bytes() == orig_bak_bytes
        assert existing_out.read_bytes() == b"EXISTING_VALID_OUTPUT"
        assert manifest.is_file()
        assert list(bak_dir.glob("*.tmp.xlsx")) == []
        assert list(dest.glob("*.tmp.xlsx")) == []

    def test_main_export_success_replaces_backup_atomically_filters_cm0_and_invalidates_stale_manifest(
        self, tmp_path: Path
    ) -> None:
        dest = tmp_path / "Iris2024"
        bak_dir = dest / "backup_before_iris2024_filter"
        bak = _write_raw_ktct_24col(bak_dir / "PLM_110C2G2US1.xlsx", part_code="110C2G2US1", desc="OLD REV")
        stale_manifest = bak_dir / "PLM_110C2G2US1.second_sources.json"
        stale_manifest.write_text('{"schema": 2, "complete": true, "units": [{"sub": "OLD"}]}', encoding="utf-8")

        fresh_export = _write_raw_ktct_24col(tmp_path / "fresh.xlsx", part_code="110C2G2US1", desc="NEW REV V2")
        specs = [
            ("BOMLine", "u0:t0", 0, "110C2G2US1"),
            ("BOMLine", "u1:t1", 1, "302XC00100"),
            ("Cm0RemovedLine", "u2:t2", 2, "302XC00101"),
        ] + [
            ("BOMLine", f"u{i}:t{i}", 2, f"302XC0010{i - 1}")
            for i in range(3, 10)
        ]
        _attach_roundtrip_xml(fresh_export, specs)

        worker = _make_worker(
            dest,
            part="110C2G2US1",
            model="Iris2024",
            download_iris_second_source=False,
            bypass_backup_cache=True,
        )
        _run_mocked_tc_export(worker, "110C2G2US1", fresh_export, tmp_path / "scratch")

        assert bak.read_bytes() == fresh_export.read_bytes()
        assert not stale_manifest.exists()
        assert list(bak_dir.glob("*.tmp.xlsx")) == []
        assert list(dest.glob("*.tmp.xlsx")) == []

        wb = openpyxl.load_workbook(dest / "PLM_110C2G2US1.xlsx", data_only=True)
        try:
            item_ids = [r[3] for r in wb.active.iter_rows(min_row=2, values_only=True)]
            root_desc = wb.active.cell(row=2, column=11).value
        finally:
            wb.close()
        assert root_desc == "NEW REV V2"
        assert "302XC00101" not in item_ids
        assert "302XC00102" in item_ids

    def test_main_export_invalidates_stale_manifest_even_if_substitute_capture_fails(
        self, tmp_path: Path
    ) -> None:
        dest = tmp_path / "Iris2024"
        bak_dir = dest / "backup_before_iris2024_filter"
        _write_raw_ktct_24col(bak_dir / "PLM_110C2G2US1.xlsx", part_code="110C2G2US1", desc="OLD REV")
        stale_manifest = bak_dir / "PLM_110C2G2US1.second_sources.json"
        stale_manifest.write_text('{"schema": 2, "complete": true, "units": []}', encoding="utf-8")
        fresh_export = _write_raw_ktct_24col(tmp_path / "fresh_iris.xlsx", part_code="110C2G2US1", desc="NEW REV")

        worker = _make_worker(
            dest,
            part="110C2G2US1",
            model="Iris2024",
            download_iris_second_source=True,
            bypass_backup_cache=True,
        )
        with patch(
            "src.gui.plm_download_dialog.extract_level2_subassembly_candidates",
            return_value=[MagicMock(thid_tail="t1")],
        ), patch(
            "src.gui.plm_download_dialog.ensure_all_level2_substitutes_captured",
            side_effect=RuntimeError("substitute capture failed"),
        ):
            with pytest.raises(RuntimeError, match="substitute capture failed"):
                _run_mocked_tc_export(worker, "110C2G2US1", fresh_export, tmp_path / "scratch")

        assert (bak_dir / "PLM_110C2G2US1.xlsx").read_bytes() == fresh_export.read_bytes()
        assert not stale_manifest.exists()

    @pytest.mark.parametrize("kind", ["cm0_only_valid", "all_rows_cm0"])
    def test_second_source_unit_failing_full_validation_preserves_existing_backup(
        self, tmp_path: Path, kind: str
    ) -> None:
        dest = tmp_path / "Iris2024"
        sub_bak_dir = dest / "backup_before_second_source_filter"
        sub_bak = _write_raw_unit_24col(
            sub_bak_dir / "PLM_3V2XC58010_MBC_90486102_01.xlsx",
            part_name="GOOD OLD GEAR",
        )
        orig_bytes = sub_bak.read_bytes()

        if kind == "cm0_only_valid":
            bad_unit = _write_27col_cm0_only_valid_names(tmp_path / "bad_unit.xlsx", part_code="MBC_90486102")
        else:
            bad_unit = _write_raw_unit_24col(tmp_path / "empty_unit.xlsx")
            _attach_roundtrip_xml(
                bad_unit,
                [
                    ("Cm0RemovedLine", "ub0", 0, "MBC_90486102"),
                    ("Cm0RemovedLine", "ub1", 1, "3V2K914A10"),
                    ("Cm0RemovedLine", "ub2", 1, "302ND11061"),
                ],
            )
        assert is_valid_raw_plm_excel(bad_unit) is True

        unit = ResolvedSecondSourceUnit(
            parent_part="302XC00223",
            parent_name="P2200 DRUM(H) UNIT PACKING",
            parent_qty=1.0,
            mbc_id="MBC_90486102",
            revision="01",
            sub_part_code="3V2XC58010",
            sub_item_name="DRUM(H) UNIT",
            boloc_model="",
        )
        worker = _make_worker(dest, model="Iris2024", bypass_backup_cache=True)

        def _fake_download(**kwargs):
            kwargs["raw_backup_dest"].parent.mkdir(parents=True, exist_ok=True)
            shutil.copy2(bad_unit, kwargs["raw_backup_dest"])
            return kwargs["raw_backup_dest"]

        with patch.object(worker, "_ensure_tc_client", return_value=MagicMock()), \
             patch("src.gui.plm_download_dialog.download_unit_raw_from_tc", side_effect=_fake_download):
            with pytest.raises(InvalidPLMExportColumnsError):
                worker._prepare_iris_second_source_units([unit], None, tmp_path / "s", "vn_pe02", "vn_pe02")

        assert sub_bak.read_bytes() == orig_bytes
        assert worker._second_source_mem_cache == {}
        assert list(sub_bak_dir.glob("*.new.xlsx")) == []

    def test_cross_model_glob_ignores_second_source_dir_and_empty_model_slug_uses_raw(
        self, qapp: QApplication, tmp_path: Path
    ) -> None:
        dest = tmp_path / "Mixed"
        _write_raw_ktct_24col(dest / "backup_before_second_source_filter" / "PLM_T10C183NL1.xlsx")
        worker = _make_worker(dest, model="---", bypass_backup_cache=False)

        with patch.object(worker, "_ensure_tc_client", side_effect=RuntimeError("reached_tc")) as m_tc:
            with pytest.raises(RuntimeError, match="reached_tc"):
                worker._process_single_tc_part(
                    part="T10C183NL1",
                    tc_client=None,
                    download_scratch=tmp_path / "scratch",
                    tc_user="vn_pe02",
                    tc_pass="vn_pe02",
                    workspace_router=BOMWorkspaceRouter(max_depth=2),
                )
            assert m_tc.call_count == 1

        # Fresh download with punctuation-only model name saves to backup_before_raw_filter (not backup_before__filter)
        fresh = _write_raw_ktct_24col(tmp_path / "fresh_raw_slug.xlsx")
        _run_mocked_tc_export(worker, "T10C183NL1", fresh, tmp_path / "scratch2")
        assert (dest / "backup_before_raw_filter" / "PLM_T10C183NL1.xlsx").is_file()
        assert not (dest / "backup_before__filter").exists()

        # Dialog backup preview also uses backup_before_raw_filter for punctuation-only model name
        dlg = PLMDownloadDialog(default_dir=tmp_path, initial_model="---", config_path=tmp_path / "settings.json")
        try:
            assert "backup_before_raw_filter" in dlg.lbl_backup_preview.text()
            assert "backup_before__filter" not in dlg.lbl_backup_preview.text()
        finally:
            dlg.close()
            dlg.deleteLater()
            qapp.processEvents()

    def test_mode_both_emits_tc_bypass_banner(self, tmp_path: Path) -> None:
        dest = tmp_path / "LeoPRT"
        worker = _make_worker(dest, mode=MODE_BOTH, bypass_backup_cache=True)
        logs: List[str] = []
        worker.log_message.connect(logs.append)

        with patch.object(
            worker,
            "_ensure_tc_client",
            side_effect=RuntimeError("Teamcenter login failed for vn_pe02: offline"),
        ), patch("src.automation.sap.connection.SAPConnectionManager", side_effect=RuntimeError("no sap")):
            worker.run()

        assert t("plm_download.worker_log_tc_bypass_cache_enabled") in logs


def test_release_version_parity() -> None:
    root = Path(__file__).resolve().parents[2]
    rel = json.loads((root / "release.json").read_text(encoding="utf-8"))
    ver = rel["version"]
    assert ver.count(".") == 2
    assert f"v{ver}" in rel["notes"]

    pkg_txt = (root / "scripts" / "package_app.py").read_text(encoding="utf-8")
    m_pkg = re.search(r'^APP_VERSION\s*=\s*"([^"]+)"', pkg_txt, re.MULTILINE)
    assert m_pkg and m_pkg.group(1) == ver

    iss_txt = (root / "installer" / "SSBOM_Manager.iss").read_text(encoding="utf-8")
    m_iss = re.search(r'#define\s+AppVersion\s+"([^"]+)"', iss_txt)
    assert m_iss and m_iss.group(1) == ver
