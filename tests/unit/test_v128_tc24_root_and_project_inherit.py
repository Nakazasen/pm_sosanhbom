"""Unit tests for v1.2.8: TC2412 root-selection/validation hotfix & project inheritance in leader_view."""

from __future__ import annotations

from datetime import date
import json
import os
import shutil
import time
from pathlib import Path
from typing import Any
from unittest.mock import MagicMock, patch

import openpyxl
import pytest

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from PyQt6.QtCore import QItemSelectionModel  # noqa: E402
from PyQt6.QtWidgets import QApplication, QCheckBox  # noqa: E402

from src.automation.tc2412.client import (  # noqa: E402
    _select_occ_tree_root_row,
    click_tc24_expand_below,
)
from src.automation.tc2412.second_source import (  # noqa: E402
    ensure_all_level2_substitutes_captured,
    pre_capture_level2_substitutes_before_full_expand,
    SecondSourceCandidate,
)
from src.automation.tc2412.selectors import TC2412Selectors  # noqa: E402
from src.automation.tc2412.standardizer import (  # noqa: E402
    InvalidPLMExportColumnsError,
    inspect_raw_plm_excel_diagnostics,
    is_valid_raw_plm_excel,
    standardize_plm_file,
    validate_raw_plm_root_row,
)
from src.gui.leader_view import (  # noqa: E402
    LeaderWorkspaceView,
    ProjectStage,
    ResumeProjectDialog,
    _resolve_stage_code,
    inspect_machine_project_dir,
    inspect_project_path,
    save_machine_project_state,
)
from src.gui.plm_download_dialog import (  # noqa: E402
    BOMDownloadItem,
    MODE_PLM,
    UnifiedBOMDownloadWorker,
)
from src.services.bom_workspace_router import BOMWorkspaceRouter  # noqa: E402

HEADERS_24 = [
    "Level", "Level", "Item Type", "Name", "1st parts", "Quantity", "2nd BOM Flag",
    "Parts Text", "Notice No", "Revision", "Release Status", "Unit Of Measure",
    "Date Released", "Is Variant Item", "Assembly Indicator", "Parts Text",
    "Element Effectivities", "Occurrence Name", "Finish Type", "Safety Part",
    "Multibody", "Spare Part", "Technology Intent", "TCUID",
]


@pytest.fixture(scope="module")
def qapp() -> QApplication:
    app = QApplication.instance()
    if app is None:
        app = QApplication([])
    return app


def _write_tc24_raw(
    path: Path,
    root_code: str,
    root_level_b: int = 0,
    root_level_a: str = "0",
    root_name: str = "TASKalfa MZ7001i",
    child_code: str = "3VC2NP0200",
    child_name: str = "SET ASSY ELEMENTS JP",
    sheet_name: str | None = None,
) -> Path:
    path.parent.mkdir(parents=True, exist_ok=True)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = sheet_name or root_code[:31]
    ws.append(HEADERS_24)
    ws.append([
        root_level_a, root_level_b, "Parts", root_code, None, "1.000", "False",
        root_name, "N00132671", "01", "Released", "Piece",
        "14-Oct-2026 16:59:00", "False", "Fixed Assembly", None,
        None, None, "None", "False", "False", "False", "In-house Design", "uid_root",
    ])
    ws.append([
        "1", root_level_b + 1, "Parts", child_code, None, "1.000", "False",
        child_name, "N00130425", "02", "Released", "Piece",
        "13-Oct-2026 15:09:00", "False", "Fixed Assembly", None,
        None, None, "None", "False", "False", "False", "In-house Design", "uid_root:uid_c1",
    ])
    wb.save(str(path))
    wb.close()
    return path


def _mock_el(
    text: str = "",
    *,
    displayed: bool = True,
    enabled: bool = True,
    attrs: dict[str, str | None] | None = None,
    on_click=None,
) -> MagicMock:
    el = MagicMock()
    el.text = text
    el.is_displayed.return_value = displayed
    el.is_enabled.return_value = enabled
    attr_map = attrs or {}
    el.get_attribute.side_effect = lambda k: attr_map.get(k)
    if on_click is not None:
        el.click.side_effect = on_click
    return el


# =============================================================================
# 1. TC2412 Root Row Selection, Scroll Reset & Fail-Closed Validation
# =============================================================================


class TestTC2412RootSelectionAndValidation:
    def test_root_row_selector_has_no_first_child_fallback(self) -> None:
        css = TC2412Selectors.ROOT_ROW[1]
        assert "data-indexnumber='0'" in css
        assert ":first-child" not in css

    def test_pre_capture_level2_substitutes_scrolls_back_to_top(self) -> None:
        scroll_calls: list[tuple[float, ...]] = []

        def _fake_scroll(driver, fractions=(0.0,), pause_sec=1.0):
            scroll_calls.append(tuple(fractions))

        with patch("src.automation.tc2412.second_source.install_or_reset_substitute_sniffer"), \
             patch("src.automation.tc2412.second_source._close_right_command_panel"), \
             patch("src.automation.tc2412.second_source._try_expand_to_level_2", return_value=True), \
             patch("src.automation.tc2412.second_source._scroll_all_table_viewports", side_effect=_fake_scroll):
            pre_capture_level2_substitutes_before_full_expand(MagicMock())

        assert scroll_calls, "Expected viewport scroll calls"
        assert scroll_calls[-1][-1] == 0.0, f"Must finish scrolled to top (0.0), got {scroll_calls}"

    def test_ensure_all_level2_substitutes_scrolls_back_to_top(self) -> None:
        scroll_calls: list[tuple[float, ...]] = []
        cand = SecondSourceCandidate(
            parent_row_idx=2,
            parent_part="302XC00223",
            parent_name="DRUM UNIT",
            parent_qty=1.0,
            tcuid="root:p1:c1",
            thid_tail="p1/c1",
        )
        with patch("src.automation.tc2412.second_source.get_captured_substitute_map", return_value=({}, {})), \
             patch("src.automation.tc2412.second_source.install_or_reset_substitute_sniffer"), \
             patch("src.automation.tc2412.second_source._close_right_command_panel"), \
             patch("src.automation.tc2412.second_source._try_expand_to_level_2", return_value=True), \
             patch(
                 "src.automation.tc2412.second_source._scroll_all_table_viewports",
                 side_effect=lambda d, fractions=(0.0,), pause_sec=1.0: scroll_calls.append(tuple(fractions)),
             ):
            ensure_all_level2_substitutes_captured(MagicMock(), MagicMock(), [cand])

        assert scroll_calls
        assert scroll_calls[-1][-1] == 0.0

    def test_select_root_row_resets_scroll_and_rejects_mismatched_subassembly(self) -> None:
        # Simulate scrolled virtual table returning a wrong sub-assembly row
        wrong_row = _mock_el("3VC2G58360 SHIELD IH PWB 100 ASSY", attrs={"data-indexnumber": "0"})
        recycled_row = _mock_el("3VC2G58900 SET SOFTWARE MLT", attrs={"data-indexnumber": "65"})
        driver = MagicMock()
        driver.execute_script.return_value = True
        driver.find_elements.return_value = [recycled_row, wrong_row]

        with patch("src.automation.tc2412.client.time.sleep", return_value=None):
            ok = _select_occ_tree_root_row(driver, expected_part_codes=("110C2N9JP1",))

        assert ok is False
        wrong_row.click.assert_not_called()
        recycled_row.click.assert_not_called()
        # Confirmed JS reset scrollTop was executed
        assert any("scrollTop = 0" in str(c.args[0]) for c in driver.execute_script.call_args_list)

    def test_select_root_row_handles_paired_pinned_and_scrollable_rows(self) -> None:
        pinned_row = _mock_el("0", attrs={"data-indexnumber": "0"})
        scroll_row = _mock_el("1-3V2XC58010 DRUM UNIT", attrs={"data-indexnumber": "0"})
        driver = MagicMock()
        driver.execute_script.return_value = False
        driver.find_elements.return_value = [pinned_row, scroll_row]

        with patch("src.automation.tc2412.client.time.sleep", return_value=None):
            ok = _select_occ_tree_root_row(driver, expected_part_codes=("3V2XC58010", "MBC_90486102"))

        assert ok is True
        scroll_row.click.assert_called_once()
        pinned_row.click.assert_not_called()

    def test_select_root_row_never_clicks_when_index_0_unmounted(self) -> None:
        driver = MagicMock()
        driver.execute_script.return_value = False
        driver.find_elements.return_value = []

        with patch("src.automation.tc2412.client.time.sleep", return_value=None):
            ok = _select_occ_tree_root_row(driver, expected_part_codes=("110C2N9JP1",))

        assert ok is False
        for c in driver.find_elements.call_args_list:
            assert ":first-child" not in c.args[1]
            assert c.args[1] == "div.aw-splm-tableRow[data-indexnumber='0']"

    def test_is_valid_raw_plm_rejects_level2_subassembly_and_wrong_root(self, tmp_path: Path) -> None:
        # Exact reproduction of Iris2024 2026-12-09 bug: Col A='0', Col B=2, Name='3VC2G58360'
        bad_l2 = _write_tc24_raw(
            tmp_path / "PLM_110C2N9JP1.xlsx",
            root_code="3VC2G58360",
            root_level_b=2,
            root_level_a="0",
            root_name="SHIELD IH PWB 100 ASSY",
            child_code="3W2XC39040",
            child_name="SHIELD IH PWB",
        )
        assert is_valid_raw_plm_excel(bad_l2) is False
        assert is_valid_raw_plm_excel(bad_l2, expected_part_codes=("110C2N9JP1",)) is False
        diag = inspect_raw_plm_excel_diagnostics(bad_l2)
        assert "root_level=2" in diag and "3VC2G58360" in diag

        with pytest.raises(InvalidPLMExportColumnsError):
            standardize_plm_file(
                bad_l2,
                tmp_path / "out_bad.xlsx",
                expected_part_codes=("110C2N9JP1",),
                require_root_level_zero=True,
            )

        # Level 0, but wrong part number
        wrong_id = _write_tc24_raw(tmp_path / "PLM_110C2H9JP2.xlsx", root_code="3VC2G58900", root_level_b=0)
        assert is_valid_raw_plm_excel(wrong_id, expected_part_codes=("110C2H9JP2",)) is False
        assert is_valid_raw_plm_excel(wrong_id, expected_part_codes=("3VC2G58900",)) is True

        # Valid Level 0 matching machine part
        good_main = _write_tc24_raw(tmp_path / "PLM_110C2N9JP1_ok.xlsx", root_code="110C2N9JP1", root_level_b=0)
        assert is_valid_raw_plm_excel(good_main, expected_part_codes=("110C2N9JP1",)) is True

        # Valid Second Source with `1-` TC sequence prefix
        good_sub = _write_tc24_raw(tmp_path / "PLM_3V2XC58010.xlsx", root_code="1-3V2XC58010", root_level_b=0)
        assert is_valid_raw_plm_excel(good_sub, expected_part_codes=("3V2XC58010", "MBC_90486102")) is True

        ok_empty, _ = validate_raw_plm_root_row([], expected_part_codes=("110C2N9JP1",))
        assert ok_empty is False

    def test_worker_rejects_poisoned_cache_and_bad_fresh_subassembly_export(self, tmp_path: Path) -> None:
        dest = tmp_path / "Iris2024"
        bak_dir = dest / "backup_before_iris2024_filter"
        poisoned_bak = _write_tc24_raw(
            bak_dir / "PLM_110C2N9JP1.xlsx",
            root_code="3VC2G58360",
            root_level_b=2,
            root_name="SHIELD IH PWB 100 ASSY",
        )
        worker = UnifiedBOMDownloadWorker(
            items=[BOMDownloadItem(part_number="110C2N9JP1")],
            mode=MODE_PLM,
            tc_account="vn_pe02",
            tc_auto_standardize=True,
            sap_plant="2200",
            sap_bom_usage="pp01",
            sap_alternative="01",
            sap_default_date=date(2026, 12, 9),
            custom_dates_map={},
            dest_dir=dest,
            model_name="Iris2024",
            part_model_map={"110C2N9JP1": "Iris2024"},
            apply_bolocbom=False,
            auto_route_workspace=False,
            download_iris_second_source=False,
            bypass_backup_cache=False,
        )
        # Poisoned cache MUST be rejected -> worker tries to connect to TC24
        with patch.object(worker, "_ensure_tc_client", side_effect=RuntimeError("must_redownload")) as m_tc:
            with pytest.raises(RuntimeError, match="must_redownload"):
                worker._process_single_tc_part(
                    part="110C2N9JP1",
                    tc_client=None,
                    download_scratch=tmp_path / "scratch1",
                    tc_user="vn_pe02",
                    tc_pass="vn_pe02",
                    workspace_router=BOMWorkspaceRouter(max_depth=2),
                )
            assert m_tc.call_count == 1

        # Fresh bad sub-assembly export MUST fail closed and NEVER overwrite a valid existing backup
        good_bak = _write_tc24_raw(bak_dir / "PLM_110C2N9JP1.xlsx", root_code="110C2N9JP1", root_level_b=0)
        good_bytes = good_bak.read_bytes()
        bad_fresh = _write_tc24_raw(tmp_path / "bad_fresh.xlsx", root_code="3VC2G58360", root_level_b=2)

        worker_bypass = UnifiedBOMDownloadWorker(
            items=[BOMDownloadItem(part_number="110C2N9JP1")],
            mode=MODE_PLM,
            tc_account="vn_pe02",
            tc_auto_standardize=True,
            sap_plant="2200",
            sap_bom_usage="pp01",
            sap_alternative="01",
            sap_default_date=date(2026, 12, 9),
            custom_dates_map={},
            dest_dir=dest,
            model_name="Iris2024",
            part_model_map={"110C2N9JP1": "Iris2024"},
            apply_bolocbom=False,
            auto_route_workspace=False,
            download_iris_second_source=False,
            bypass_backup_cache=True,
        )
        fake_driver = MagicMock()
        fake_client = MagicMock(driver=fake_driver)
        fake_driver.find_elements.return_value = []
        panel = MagicMock()
        panel.find_elements.return_value = []
        export_btn = MagicMock(text="Export")
        export_btn.get_attribute.return_value = ""
        dl_dirs: list[Path] = []
        fake_driver.execute_cdp_cmd.side_effect = lambda cmd, p: dl_dirs.append(Path(p["downloadPath"]))
        fake_driver.execute_script.side_effect = lambda s, *a: (
            shutil.copy2(bad_fresh, dl_dirs[0] / "3VC2G58360.xlsx") if a and a[0] is export_btn and dl_dirs else None
        )
        wait_seq = iter([MagicMock(), [], panel, export_btn])
        fake_wait = MagicMock()
        fake_wait.until.side_effect = lambda *a, **k: next(wait_seq)

        with patch.object(worker_bypass, "_ensure_tc_client", return_value=fake_client), \
             patch("selenium.webdriver.support.ui.WebDriverWait", return_value=fake_wait), \
             patch("src.automation.tc2412.client.click_tc24_expand_below", return_value=True) as m_exp, \
             patch("src.automation.tc2412.client.safe_trigger_export_to_excel"), \
             patch("src.gui.plm_download_dialog.ensure_ktct_trong_arrangement", return_value=True), \
             patch("src.gui.plm_download_dialog.time.sleep"):
            with pytest.raises(InvalidPLMExportColumnsError):
                worker_bypass._process_single_tc_part(
                    part="110C2N9JP1",
                    tc_client=None,
                    download_scratch=tmp_path / "scratch2",
                    tc_user="vn_pe02",
                    tc_pass="vn_pe02",
                    workspace_router=BOMWorkspaceRouter(max_depth=2),
                )
            assert m_exp.call_args.kwargs.get("expected_part_codes") == ("110C2N9JP1",)

        assert good_bak.read_bytes() == good_bytes
        assert not (dest / "PLM_110C2N9JP1.xlsx").exists()


# =============================================================================
# 2. Project Inheritance & Resume Enhancements in LeaderWorkspaceView
# =============================================================================


def _make_iris_date_container(tmp_path: Path) -> Path:
    root = tmp_path / "SO SANH PLM-CTTT-R3" / "Iris2024" / "MP" / "2026.12"
    (root / "backup_before_iris2024_filter").mkdir(parents=True)
    (root / "backup_before_iris2024_filter" / "PLM_110C2N9JP1.xlsx").write_bytes(b"backup")
    for code in ("110C2H9JP2", "110C2N9JP1"):
        mdir = root / code
        mdir.mkdir(parents=True)
        save_machine_project_state(
            mdir,
            {
                "machine_code": code,
                "model_name": "Iris2024",
                "variant_model": "Iris2024",
                "stage": "ma1",
                "step1_completed": True,
                "last_active_step": 3,
                "cttt_total": 2,
                "cttt_ok": 0,
            },
        )
        (mdir / "Chien_mecha1.2.xlsm").write_bytes(b"dummy")
        (mdir / "Tuan_PTHTCT.xlsm").write_bytes(b"dummy")
    return root


class TestProjectInheritanceAndResume:
    def test_inspect_project_path_prefers_metadata_model_and_skips_yyyy_mm(self, tmp_path: Path) -> None:
        container = _make_iris_date_container(tmp_path)
        info = inspect_project_path(container)
        assert info["is_container"] is True
        assert info["model_name"] == "Iris2024"
        assert info["model_name"] != "2026.12"
        assert info["stage"] == "MP"
        codes = sorted(m["machine_code"] for m in info["machines"])
        assert codes == ["110C2H9JP2", "110C2N9JP1"]
        assert sorted(info["assigned_engineers"]) == ["Chien_mecha1.2", "Tuan_PTHTCT"]

    @pytest.mark.parametrize(
        "raw_stage,rel_dir,codes,expected",
        [
            ("ma1", "Iris2024/MP/2026.12", ("110C2N9JP1",), "MP"),
            ("ma1", "Iris2024/PP/2026.12", ("110C2N9JP0",), "PP"),
            ("ma1", "CustomDir", ("110C2N9JP1",), "MP"),
            ("maT", "LEO/DMT/2026.11", ("T10C172US1",), "DMT"),
            ("maT", "Spica/PMT/2026.10", ("T10C0P3NL0",), "PMT"),
            ("maT", "CustomDir", ("T10C172US1",), "DMT"),
            ("", "Iris2024/PP/2026.12", ("110C2N9JP0",), "PP"),
            ("PMT (maT - tiền tố T10)", "Other", ("T10C0P3NL0",), "PMT"),
        ],
    )
    def test_resolve_stage_code_maps_ma1_and_maT_with_parent_hint(
        self, tmp_path: Path, raw_stage: str, rel_dir: str, codes: tuple[str, ...], expected: str
    ) -> None:
        assert _resolve_stage_code(raw_stage, folder_path=tmp_path / rel_dir, machine_codes=codes) == expected

    def test_resume_project_from_info_maps_stage_and_restores_staff_fallbacks(
        self, qapp: QApplication, tmp_path: Path
    ) -> None:
        container = tmp_path / "Iris2024" / "PP" / "2026.12"
        mdir = container / "110C2H9JP0"
        (mdir / "phutrach").mkdir(parents=True)
        # Legacy metadata without assigned_engineers; fallback to last_archived_files.member_files
        save_machine_project_state(
            mdir,
            {
                "machine_code": "110C2H9JP0",
                "model_name": "Iris2024",
                "stage": "ma1",
                "last_archived_files": {
                    "member_files": ["Chien_mecha1.2.xlsm", "Tuan_PTHTCT.xlsm"],
                },
            },
        )
        m_info = inspect_machine_project_dir(mdir, base_dir=container)
        assert m_info["stage"] == "PP"
        assert m_info["assigned_engineers"] == ["Chien_mecha1.2", "Tuan_PTHTCT"]

        view = LeaderWorkspaceView(base_dir=tmp_path)
        try:
            # Ensure we have at least 1 matching engineer in staff_roster to test restoration
            if view.state.staff_roster:
                target_eng = view.state.staff_roster[0].engineer_name
                m_info_explicit = dict(m_info)
                m_info_explicit["stage"] = "ma1"
                m_info_explicit["assigned_engineers"] = [target_eng]
                view.resume_project_from_info(m_info_explicit, target_step=0)
                assert view.step1_widget.stage_combo.currentIndex() == 1  # PP
                assert view.state.stage == ProjectStage.MA_1
                assert view.state.staff_roster[0].is_applied is True
                if len(view.state.staff_roster) > 1:
                    assert view.state.staff_roster[1].is_applied is False
                # Verify maT + PMT
                pmt_dir = tmp_path / "Spica" / "PMT" / "2026.12" / "T10C0P3NL0"
                pmt_dir.mkdir(parents=True)
                save_machine_project_state(pmt_dir, {"machine_code": "T10C0P3NL0", "model_name": "Spica", "stage": "maT"})
                view.resume_project_from_info(
                    {"machine_code": "T10C0P3NL0", "model_name": "Spica", "stage": "maT", "folder_path": pmt_dir},
                    target_step=0,
                )
                assert view.step1_widget.stage_combo.currentIndex() == 3  # PMT
                assert view.state.stage == ProjectStage.MA_T
        finally:
            view.close()
            view.deleteLater()
            qapp.processEvents()

    def test_inherit_banner_detects_projects_without_overwriting_table_until_clicked(
        self, qapp: QApplication, tmp_path: Path
    ) -> None:
        container = _make_iris_date_container(tmp_path)
        view = LeaderWorkspaceView(base_dir=tmp_path / "empty_ws")
        try:
            step1 = view.step1_widget
            # Clear Table 1.2 and add an unrelated code to ensure non-destructive suggestion
            step1._is_updating_machine_table = True
            try:
                step1.machine_table.setRowCount(0)
                step1._add_machine_row(code="110OTHER99", model_name="Virgo")
            finally:
                step1._is_updating_machine_table = False

            step1.edit_base_dir.setText(str(container))
            step1.refresh_resume_banner(async_scan=False)

            assert not step1.inherit_banner_frame.isHidden()
            assert "110C2H9JP2" in step1.lbl_inherit_banner.text()
            assert "110C2N9JP1" in step1.lbl_inherit_banner.text()
            assert "Iris2024" in step1.lbl_inherit_banner.text()
            assert "backup_before" not in step1.lbl_inherit_banner.text().lower()
            # Table 1.2 MUST NOT be overwritten before clicking!
            assert step1.get_active_machine_codes() == ["110OTHER99"]

            # Click Load button -> populates both machines, sets model & stage, hides inherit banner
            step1.btn_inherit_load.click()
            qapp.processEvents()
            assert sorted(step1.get_active_machine_codes()) == ["110C2H9JP2", "110C2N9JP1"]
            assert step1.model_combo.currentText() == "Iris2024"
            assert step1.stage_combo.currentIndex() == 0  # MP
            assert step1.inherit_banner_frame.isHidden()

            # Also works asynchronously when Table 1.2 is completely empty
            step1._is_updating_machine_table = True
            try:
                step1.machine_table.setRowCount(0)
            finally:
                step1._is_updating_machine_table = False
            step1.refresh_resume_banner(async_scan=True)
            deadline = time.monotonic() + 5.0
            while step1.inherit_banner_frame.isHidden() and time.monotonic() < deadline:
                qapp.processEvents()
                time.sleep(0.02)
            assert not step1.inherit_banner_frame.isHidden()
            assert step1.machine_table.rowCount() == 0
        finally:
            view.close()
            view.deleteLater()
            qapp.processEvents()

    def test_resume_dialog_supports_multi_row_selection(self, qapp: QApplication, tmp_path: Path) -> None:
        container = _make_iris_date_container(tmp_path)
        dlg = ResumeProjectDialog(base_dir=container)
        try:
            assert dlg.project_table.rowCount() == 2
            sel = dlg.project_table.selectionModel()
            sel.clearSelection()
            for r in (0, 1):
                sel.select(
                    dlg.project_table.model().index(r, 0),
                    QItemSelectionModel.SelectionFlag.Select | QItemSelectionModel.SelectionFlag.Rows,
                )
            dlg._on_open_selected_clicked()
            assert dlg.selected_project_info is not None
            assert dlg.selected_project_info["is_container"] is True
            assert dlg.selected_project_info["is_multi_selection"] is True
            assert dlg.selected_project_info["model_name"] == "Iris2024"
            assert dlg.selected_project_info["stage"] == "MP"
            assert sorted(m["machine_code"] for m in dlg.selected_project_info["machines"]) == [
                "110C2H9JP2",
                "110C2N9JP1",
            ]
        finally:
            dlg.close()
            dlg.deleteLater()
            qapp.processEvents()

    def test_inherit_i18n_keys_parity_across_locales(self) -> None:
        repo_root = Path(__file__).resolve().parents[2]
        keys = (
            "leader.step1.banner_inherit_text",
            "leader.step1.btn_inherit_load",
            "leader.step1.tip_inherit_load",
        )
        all_sets = {}
        for lang in ("vi", "ja", "zh"):
            data = json.loads((repo_root / "locales" / f"{lang}.json").read_text(encoding="utf-8"))
            all_sets[lang] = set(data.keys())
            for k in keys:
                assert k in data and data[k].strip()
        assert all_sets["vi"] == all_sets["ja"] == all_sets["zh"]
