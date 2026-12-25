"""Unit tests for 25+ BOM UI responsiveness, fast OOXML Q2 peeking, and Selective vs Full BOM consolidation."""

from __future__ import annotations

import os
import shutil
import threading
import time
import zipfile
from pathlib import Path
from typing import Any

import openpyxl
import pytest
from PyQt6.QtCore import Qt, QThread
from PyQt6.QtWidgets import QApplication, QMessageBox

from src.gui.async_scan import GenerationalScanController, run_bounded_parallel
from src.gui.leader_view import (
    _DETACHED_BATCH_WORKERS,
    BatchMasterBomWorker,
    LeaderWorkspaceView,
    MachineBatchPickerDialog,
    MachineDirIndex,
    ResumeProjectDialog,
    _clear_member_workbook_cache,
    _fast_peek_xlsm_q2_ok,
    _quick_check_member_q2_ok,
    save_machine_project_state,
)


@pytest.fixture
def qapp() -> QApplication:
    app = QApplication.instance()
    if app is None:
        app = QApplication([])
    return app


def _make_plm_xlsx(path: Path, part_code: str = "302K901010", qty: float = 2.0) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append([
        "Home", "Level", "Item Type", "Item ID", "Has Children", "Quantity",
        "1st Parts", "2nd BOM Flag", "Occurrence Effectivities",
        "Item Revision Projects List", "Item Name", "Notice No", "Item Rev", "Item Rev Status",
    ])
    ws.append(["", "1", "Part", part_code, "False", f"{qty:.3f}", "", "", "", "", "BRACKET", "", "01", "Released"])
    wb.save(path)
    wb.close()


def _make_r3_xls(path: Path, part_code: str = "302K901010", qty: float = 2.0) -> None:
    lines = [
        "Dynamic List Display", "", "Multilevel BOM",
        *(f"Meta {i}" for i in range(4, 10)),
        "\tExplosion level\tItem Number\tItem cat.\tComponent number\tAsm\tRevLev\tMP Ind.\tObject description\tBulk\tQuantity\tUn",
        "",
        f"\t.1\t0010\tL\t{part_code}\t\t01\t\tBRACKET\t\t{qty:.3f}\tPC",
    ]
    path.write_bytes(("\r\n".join(lines) + "\r\n").encode("utf-16"))


def _make_member_xlsm(
    path: Path,
    *,
    q2_val: str = "OK",
    rows: int = 1,
    part_prefix: str = "302K90",
    sheet_name: str = "CTTT",
    add_vba_bin: bool = False,
) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = sheet_name
    if q2_val is not None:
        ws["Q2"] = q2_val
    ws.cell(row=2, column=1, value="SUB")
    ws.cell(row=2, column=3, value="MÃ LINH KIỆN")
    for idx in range(rows):
        r = 3 + idx
        ws.cell(row=r, column=1, value="HONTAI")
        ws.cell(row=r, column=2, value=f"{idx + 1:02d}")
        ws.cell(row=r, column=3, value=f"{part_prefix}{idx + 1010:04d}")
        ws.cell(row=r, column=4, value=f"PART_{idx + 1}")
        ws.cell(row=r, column=5, value=2.0)
    wb.save(path)
    wb.close()

    if add_vba_bin:
        with zipfile.ZipFile(path, "a") as zf:
            zf.writestr("xl/vbaProject.bin", b"FAKE_VBA_BINARY")


class TestFastPeekAndAsyncHelpers:
    def test_fast_peek_xlsm_q2_ok_parity_and_no_openpyxl(
        self, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        _clear_member_workbook_cache()

        f_ok = tmp_path / "ok.xlsm"
        f_ok_ws = tmp_path / "ok_spaces.xlsm"
        f_ng = tmp_path / "ng.xlsm"
        f_empty = tmp_path / "empty.xlsm"
        f_missing_sheet = tmp_path / "nosheet.xlsm"
        f_corrupt = tmp_path / "corrupt.xlsm"

        _make_member_xlsm(f_ok, q2_val="OK", add_vba_bin=True)
        _make_member_xlsm(f_ok_ws, q2_val="  ok  ")
        _make_member_xlsm(f_ng, q2_val="NG")
        _make_member_xlsm(f_empty, q2_val="")
        _make_member_xlsm(f_missing_sheet, q2_val="OK", sheet_name="Sheet1")
        f_corrupt.write_bytes(b"not a zip file at all")

        # Also craft a raw inlineStr OOXML workbook to verify inlineStr handling
        f_inline = tmp_path / "inline.xlsm"
        with zipfile.ZipFile(f_inline, "w") as zf:
            zf.writestr(
                "xl/workbook.xml",
                '<?xml version="1.0" encoding="UTF-8"?>'
                '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
                'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
                '<sheets><sheet name="CTTT" sheetId="1" r:id="rId1"/></sheets></workbook>',
            )
            zf.writestr(
                "xl/_rels/workbook.xml.rels",
                '<?xml version="1.0" encoding="UTF-8"?>'
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                '<Relationship Id="rId1" Target="worksheets/sheet1.xml"/></Relationships>',
            )
            zf.writestr(
                "xl/worksheets/sheet1.xml",
                '<?xml version="1.0" encoding="UTF-8"?>'
                '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
                '<sheetData><row r="2"><c r="Q2" t="inlineStr"><is><t>OK</t></is></c></row></sheetData>'
                '</worksheet>',
            )

        # Ensure _fast_peek_xlsm_q2_ok NEVER calls openpyxl.load_workbook
        def _forbid_openpyxl(*args: Any, **kwargs: Any) -> Any:
            raise AssertionError("openpyxl.load_workbook must not be called by _fast_peek_xlsm_q2_ok")

        monkeypatch.setattr(openpyxl, "load_workbook", _forbid_openpyxl)

        assert _fast_peek_xlsm_q2_ok(f_ok) is True
        assert _fast_peek_xlsm_q2_ok(f_ok_ws) is True
        assert _fast_peek_xlsm_q2_ok(f_inline) is True
        assert _fast_peek_xlsm_q2_ok(f_ng) is False
        assert _fast_peek_xlsm_q2_ok(f_empty) is False
        # Matches _inspect_member_workbook_cached: falls back to first sheet when 'CTTT' absent
        assert _fast_peek_xlsm_q2_ok(f_missing_sheet) is True
        assert _fast_peek_xlsm_q2_ok(f_corrupt) is None

        # _quick_check_member_q2_ok should also succeed without touching openpyxl for valid files
        assert _quick_check_member_q2_ok(f_ok) is True
        assert _quick_check_member_q2_ok(f_ng) is False

    def test_run_bounded_parallel_preserves_order_and_honors_cancel(self) -> None:
        items = list(range(24))
        res = run_bounded_parallel(items, lambda x: x * 3, max_workers=6)
        assert res == [x * 3 for x in items]

        # Cooperative cancellation stops scheduling remaining work
        called = 0
        cancel_flag = {"stop": False}

        def _work(x: int) -> int:
            nonlocal called
            called += 1
            if x >= 3:
                cancel_flag["stop"] = True
            return x

        partial = run_bounded_parallel(
            items, _work, max_workers=2, cancel_check=lambda: cancel_flag["stop"]
        )
        assert len(partial) < len(items)


class TestLargeProjectResponsiveness:
    def test_25_machines_step_transitions_zero_openpyxl_on_ui_thread(
        self, qapp: QApplication, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        """25 machines x 9 .xlsm files (225 workbooks): Step 1<->2<->4 transitions do 0 openpyxl calls."""
        base_dir = tmp_path / "Virgo2" / "PMT"
        base_dir.mkdir(parents=True, exist_ok=True)

        # Build ONE valid template .xlsm once and copy bytes across 225 files for fast test setup
        tpl_xlsm = tmp_path / "_tpl.xlsm"
        _make_member_xlsm(tpl_xlsm, q2_val="OK", add_vba_bin=True)
        tpl_bytes = tpl_xlsm.read_bytes()
        plm_tpl = tmp_path / "_plm.xlsx"
        _make_plm_xlsx(plm_tpl)
        plm_bytes = plm_tpl.read_bytes()
        r3_tpl = tmp_path / "_r3.xls"
        _make_r3_xls(r3_tpl)
        r3_bytes = r3_tpl.read_bytes()

        codes = [f"T10C4{i:02d}US0" for i in range(25)]
        for code in codes:
            m_dir = base_dir / code
            m_dir.mkdir(parents=True, exist_ok=True)
            (m_dir / f"PLM_{code}.xlsx").write_bytes(plm_bytes)
            (m_dir / f"R3_{code}.xls").write_bytes(r3_bytes)
            for eng_idx in range(9):
                (m_dir / f"Eng{eng_idx}_mecha.xlsm").write_bytes(tpl_bytes)
            save_machine_project_state(
                m_dir,
                {
                    "machine_code": code,
                    "model_name": "VIRGO2",
                    "stage": "PMT",
                    "step1_completed": True,
                    "step2_completed": True,
                },
            )

        view = LeaderWorkspaceView(base_dir=base_dir)
        step1 = view.step1_widget
        step1.model_combo.setCurrentText("VIRGO2")
        step1.machine_table.setRowCount(0)
        for code in codes:
            step1._add_machine_row(code=code, model_name="VIRGO2")
            r = step1.machine_table.rowCount() - 1
            step1.machine_table.item(r, 1).setData(Qt.ItemDataRole.UserRole, str(base_dir / code))
        view.state.step1_completed = True
        view.state.step3_completed = True

        openpyxl_calls: list[Any] = []
        orig_load = openpyxl.load_workbook

        def _spy_load(*args: Any, **kwargs: Any) -> Any:
            openpyxl_calls.append(args)
            return orig_load(*args, **kwargs)

        monkeypatch.setattr(openpyxl, "load_workbook", _spy_load)

        t0 = time.perf_counter()
        view.switch_to_step(1)  # Step 1 -> Step 2
        view.switch_to_step(3)  # Step 2 -> Step 4
        view.switch_to_step(0)  # Step 4 -> Step 1
        view.go_next_step()     # Step 1 -> Step 2
        view.switch_to_step(3)  # Step 2 -> Step 4
        elapsed = time.perf_counter() - t0

        assert openpyxl_calls == [], f"Unexpected openpyxl calls during navigation: {len(openpyxl_calls)}"
        assert elapsed < 2.5, f"Step transitions took too long: {elapsed:.2f}s"
        assert len(view.step4_widget._kanban_cards_by_code) == 25

        # Clicking between cached Kanban cards must NOT trigger disk scans
        resolve_calls: list[str] = []
        monkeypatch.setattr(
            view.step4_widget,
            "_resolve_machine_dir_and_files",
            lambda *a, **k: resolve_calls.append("called"),
        )
        view.step4_widget._on_kanban_card_clicked(codes[5])
        view.step4_widget._on_kanban_card_clicked(codes[17])
        assert resolve_calls == []
        view.close()

    def test_resume_dialog_busy_indicators_and_clean_close(
        self, qapp: QApplication, tmp_path: Path
    ) -> None:
        dlg = ResumeProjectDialog(base_dir=tmp_path)
        assert hasattr(dlg, "lbl_scan_status")
        assert hasattr(dlg, "progress_scan")
        assert isinstance(dlg._scan_ctrl, GenerationalScanController)
        dlg._set_scan_busy(True, "Scanning...")
        assert dlg.progress_scan.isHidden() is False
        assert dlg.btn_refresh.isEnabled() is False
        dlg._set_scan_busy(False)
        assert dlg.progress_scan.isHidden() is True
        assert dlg.btn_refresh.isEnabled() is True
        dlg.close()


class TestSelectiveVsFullConsolidation:
    def _setup_five_machines(
        self, view: LeaderWorkspaceView, tmp_path: Path
    ) -> dict[str, Path]:
        step1 = view.step1_widget
        step1.model_combo.setCurrentText("VIRGO2")
        step1.machine_table.setRowCount(0)
        codes = ["T10C4A2US0", "T10C4B2US0", "T10C4C3NL0", "T10C4D2US0", "T10C4F3NL0"]
        for c in codes:
            step1._add_machine_row(code=c, model_name="VIRGO2")
        step1.sync_state_from_ui()

        dirs: dict[str, Path] = {}
        for m in view.state.machines:
            m_dir = tmp_path / "VIRGO2" / m.machine_code
            m_dir.mkdir(parents=True, exist_ok=True)
            m.folder_path = m_dir
            dirs[m.machine_code] = m_dir
            _make_plm_xlsx(m_dir / f"PLM_{m.machine_code}.xlsx")
            _make_r3_xls(m_dir / f"R3_{m.machine_code}.xls")
            _make_member_xlsm(m_dir / "Chinh_mecha1.1.xlsm", q2_val="OK", rows=2)

        # Machine 0 already has an existing BOM
        (dirs[codes[0]] / f"BOM_{codes[0]}.xlsm").write_bytes(b"OLD_BOM_CONTENT" * 50)
        return dirs

    def test_step4_selective_single_multi_and_full_batch_modes(
        self, qapp: QApplication, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        monkeypatch.setenv("SSBOM_DISABLE_EXCEL_COM", "1")
        monkeypatch.setattr("src.reporting.form_ssbom_builder.is_unc_path_accessible", lambda *a, **k: False)
        monkeypatch.setattr(QMessageBox, "information", lambda *a, **k: None)
        # Choose No ("Only create missing") when asked about existing BOM
        monkeypatch.setattr(QMessageBox, "question", lambda *a, **k: QMessageBox.StandardButton.No)

        view = LeaderWorkspaceView(base_dir=tmp_path)
        dirs = self._setup_five_machines(view, tmp_path)
        step4 = view.step4_widget
        step4.radio_form_modern.setChecked(True)
        step4.sync_machine_combo()

        # 1. With 0 cards checked, btn_gen_report targets ONLY active combo machine
        step4._deselect_all_machines()
        step4.combo_active_machine.setCurrentText("T10C4B2US0")
        assert "T10C4B2US0" in step4.btn_gen_report.text()
        assert "5" in step4.btn_gen_all.text()

        summary_single = step4.execute_batch_master_bom(run_async=False)
        assert summary_single is not None
        assert summary_single["ok"] == ["T10C4B2US0"]
        assert (dirs["T10C4B2US0"] / "BOM_T10C4B2US0.xlsm").exists()
        # Unselected pending machines remain untouched
        assert not (dirs["T10C4C3NL0"] / "BOM_T10C4C3NL0.xlsm").exists()
        assert not (dirs["T10C4D2US0"] / "BOM_T10C4D2US0.xlsm").exists()
        assert not (dirs["T10C4F3NL0"] / "BOM_T10C4F3NL0.xlsm").exists()

        # 2. Selective multi-machine (check 2 specific cards -> only those 2 run)
        step4.set_selected_codes(["T10C4C3NL0", "T10C4D2US0"])
        assert "2" in step4.btn_gen_report.text()
        summary_sel = step4.execute_batch_master_bom(run_async=False)
        assert summary_sel is not None
        assert summary_sel["ok"] == ["T10C4C3NL0", "T10C4D2US0"]
        assert (dirs["T10C4C3NL0"] / "BOM_T10C4C3NL0.xlsm").exists()
        assert (dirs["T10C4D2US0"] / "BOM_T10C4D2US0.xlsm").exists()
        # T10C4F3NL0 still untouched
        assert not (dirs["T10C4F3NL0"] / "BOM_T10C4F3NL0.xlsm").exists()

        # 3. Full batch mode (all 5 active machines -> skips 4 existing because No, creates last missing T10C4F3NL0)
        all_codes = [m.machine_code for m in view.state.machines if not m.is_excluded]
        summary_all = step4.execute_batch_master_bom(target_codes=all_codes, run_async=False)
        assert summary_all is not None
        assert summary_all["ok"] == ["T10C4F3NL0"]
        assert len(summary_all["skipped"]) == 4
        assert (dirs["T10C4F3NL0"] / "BOM_T10C4F3NL0.xlsm").exists()
        view.close()

    def test_machine_batch_picker_dialog_filters_and_paste(self, qapp: QApplication) -> None:
        rows = [
            {"code": "T10C4A2US0", "model": "VIRGO2", "has_plm": True, "has_r3": True, "has_bom": True, "cttt_ready": True, "cttt_text": "2/2 OK"},
            {"code": "T10C4B2US0", "model": "VIRGO2", "has_plm": True, "has_r3": True, "has_bom": False, "cttt_ready": True, "cttt_text": "2/2 OK"},
            {"code": "T10C4C3NL0", "model": "VIRGO2", "has_plm": True, "has_r3": False, "has_bom": False, "cttt_ready": False, "cttt_text": "1/2 OK"},
        ]
        dlg = MachineBatchPickerDialog(rows, preselected_codes={"T10C4A2US0"}, show_cttt_ok_filter=True)
        assert dlg.get_checked_codes() == ["T10C4A2US0"]

        # Quick filter: missing BOM
        dlg.btn_pick_missing_bom.click()
        assert dlg.get_checked_codes() == ["T10C4B2US0", "T10C4C3NL0"]

        # Quick filter: ready sources (PLM+R3)
        dlg.btn_pick_ready_src.click()
        assert dlg.get_checked_codes() == ["T10C4A2US0", "T10C4B2US0"]

        # Quick filter: CTTT 100% OK
        dlg.btn_pick_cttt_ok.click()
        assert dlg.get_checked_codes() == ["T10C4A2US0", "T10C4B2US0"]

        # Paste codes from Excel (mixed delimiters + 1 unknown code)
        dlg.edit_paste_codes.setText("t10c4b2us0, T10C4C3NL0; UNKNOWN999")
        dlg.btn_apply_paste.click()
        assert dlg.get_checked_codes() == ["T10C4B2US0", "T10C4C3NL0"]
        assert "UNKNOWN999" in dlg.lbl_paste_feedback.text()

        # Search filter hides non-matching rows
        dlg.edit_search.setText("C3NL0")
        assert dlg.table.isRowHidden(0) is True
        assert dlg.table.isRowHidden(1) is True
        assert dlg.table.isRowHidden(2) is False
        dlg.close()

    def test_batch_master_bom_worker_cancel_stops_after_current_machine(
        self, qapp: QApplication, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        processed: list[str] = []

        def _make_task(code: str) -> dict[str, Any]:
            m_dir = tmp_path / code
            m_dir.mkdir(parents=True, exist_ok=True)
            plm = m_dir / f"PLM_{code}.xlsx"
            r3 = m_dir / f"R3_{code}.xls"
            plm.write_bytes(b"p")
            r3.write_bytes(b"r")
            return {
                "machine_code": code,
                "model_name": "VIRGO2",
                "machine_dir": m_dir,
                "plm_file": plm,
                "r3_file": r3,
                "member_count": 1,
                "cttt_rows": [{"MÃ LINH KIỆN": "302K901010", "SỐ LƯỢNG": 1.0}],
                "msi_rows": [],
                "label_rows": [],
            }

        tasks = [_make_task(c) for c in ("M1", "M2", "M3")]
        worker = BatchMasterBomWorker(
            tasks=tasks,
            form_mode="modern_python",
            template_path=None,
            base_dir=tmp_path,
            staff_roster=[],
            overwrite_existing=True,
            strict_inputs=True,
        )

        import src.gui.leader_view as lv_mod

        class _FakeExcelGen:
            def generate_report(self, **kwargs: Any) -> Path:
                out_p: Path = kwargs["output_path"]
                out_p.write_bytes(b"OK")
                code = out_p.stem.replace("BOM_", "")
                processed.append(code)
                if code == "M1":
                    worker.request_cancel()
                return out_p

        monkeypatch.setattr(lv_mod, "ExcelReportGenerator", _FakeExcelGen)
        monkeypatch.setattr(
            lv_mod.FormSsbomTemplateBuilder, "_archive_inputs_after_build", staticmethod(lambda **k: None)
        )
        summaries: list[dict[str, Any]] = []
        worker.batch_finished.connect(lambda s: summaries.append(s))
        worker.run()

        assert processed == ["M1"]
        assert len(summaries) == 1
        assert summaries[0]["ok"] == ["M1"]
        assert summaries[0]["cancelled"] == ["M2", "M3"]

    def test_step3_selective_consolidation_preselects_step4(
        self, qapp: QApplication, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        monkeypatch.setattr(QMessageBox, "information", lambda *a, **k: None)

        view = LeaderWorkspaceView(base_dir=tmp_path)
        step1 = view.step1_widget
        step1.model_combo.setCurrentText("VIRGO2")
        step1.machine_table.setRowCount(0)
        for code in ("M_READY", "M_PARTIAL", "M_PENDING"):
            step1._add_machine_row(code=code, model_name="VIRGO2")
        step1.sync_state_from_ui()

        for m in view.state.machines:
            m_dir = tmp_path / "VIRGO2" / m.machine_code
            m_dir.mkdir(parents=True, exist_ok=True)
            m.folder_path = m_dir

        # M_READY: 2/2 OK
        _make_member_xlsm(tmp_path / "VIRGO2" / "M_READY" / "EngA_mecha.xlsm", q2_val="OK", rows=3)
        _make_member_xlsm(tmp_path / "VIRGO2" / "M_READY" / "EngB_mecha.xlsm", q2_val="OK", rows=2)
        # M_PARTIAL: 1 OK + 1 missing Q2='OK' but has 5 real rows
        _make_member_xlsm(tmp_path / "VIRGO2" / "M_PARTIAL" / "EngA_mecha.xlsm", q2_val="OK", rows=2)
        _make_member_xlsm(tmp_path / "VIRGO2" / "M_PARTIAL" / "EngB_mecha.xlsm", q2_val="", rows=5)
        # M_PENDING: 0/2 OK
        _make_member_xlsm(tmp_path / "VIRGO2" / "M_PENDING" / "EngA_mecha.xlsm", q2_val="", rows=0)

        step3 = view.step3_widget
        step3.scan_submissions(async_scan=False)

        per_mach = step3.get_per_machine_submission_summary()
        assert per_mach["M_READY"]["ready"] is True
        assert per_mach["M_READY"]["ok"] == 2
        assert per_mach["M_PARTIAL"]["ready"] is False
        assert per_mach["M_PARTIAL"]["pending"] == [("EngB_mecha", 5)]
        assert per_mach["M_PENDING"]["ready"] is False

        # Full consolidation remains locked (fail-closed), while selective button is enabled!
        assert step3.btn_consolidate.isEnabled() is False
        assert step3.btn_consolidate_selected.isEnabled() is True

        # Selective consolidation for M_READY only -> advances to Step 4 with M_READY pre-selected!
        ok = step3.execute_consolidation(
            target_codes=["M_READY"],
            allow_unconfirmed=False,
            silent=True,
            navigate_step4=True,
        )
        assert ok is True
        assert view.step_stack.currentIndex() == 3
        assert view.step4_widget.get_selected_machine_codes() == ["M_READY"]
        assert view.step4_widget.combo_active_machine.currentText() == "M_READY"
        assert len(view.state.consolidated_cttt) == 5  # 3 + 2 rows from M_READY only

        # Selective consolidation with leader override for M_PARTIAL captures its 5-row unconfirmed file too
        ok_partial = step3.execute_consolidation(
            target_codes=["M_PARTIAL"],
            allow_unconfirmed=True,
            silent=True,
            navigate_step4=False,
        )
        assert ok_partial is True
        partial_rows = [r for r in view.state.consolidated_cttt if r.get("machine_code") == "M_PARTIAL"]
        assert len(partial_rows) == 7  # 2 + 5 rows
        view.close()


class TestMultithreadedAndRealAsyncSafety:
    """Real multi-threaded & QThread async tests covering P0/P1 concurrency invariants."""

    def test_machine_dir_index_thread_safety_under_6_concurrent_threads(
        self, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        """P0-1: Concurrent resolve() from 6 threads with SMB-like scandir delay returns 24/24 folders."""
        expected: dict[str, tuple[str, Path]] = {}
        for i in range(12):
            c_v = f"T10C4{i:02d}US0"
            p_v = tmp_path / "Virgo2" / "PMT" / "2026.12" / c_v
            p_v.mkdir(parents=True, exist_ok=True)
            expected[c_v] = ("Virgo2", p_v)

            c_i = f"110C2{i:02d}JP0"
            p_i = tmp_path / "Iris2024" / "MP" / c_i
            p_i.mkdir(parents=True, exist_ok=True)
            expected[c_i] = ("Iris2024", p_i)

        idx = MachineDirIndex(tmp_path)
        orig_scandir = os.scandir
        scan_counts: dict[str, int] = {}
        count_lock = threading.Lock()

        def _slow_scandir(path: Any) -> Any:
            key = str(path).lower()
            with count_lock:
                scan_counts[key] = scan_counts.get(key, 0) + 1
            # Artificial delay forces threads 2-6 to collide with thread 1 during scan
            time.sleep(0.015)
            return orig_scandir(path)

        monkeypatch.setattr("src.gui.leader_view.os.scandir", _slow_scandir)

        items = list(expected.items())
        resolved = run_bounded_parallel(
            items,
            lambda pair: (pair[0], idx.resolve(pair[1][0], pair[0])),
            max_workers=6,
        )

        assert len(resolved) == 24
        for code, got_path in resolved:
            assert got_path == expected[code][1], f"Race miss for {code}: got {got_path}"
        # Root & model directories must be scanned at most once despite 6 concurrent threads
        assert scan_counts.get(str(tmp_path).lower(), 0) == 1
        assert scan_counts.get(str(tmp_path / "Virgo2").lower(), 0) == 1
        assert scan_counts.get(str(tmp_path / "Iris2024").lower(), 0) == 1

    def test_step4_run_async_true_locked_pickup_live_kanban_and_safe_close(
        self, qapp: QApplication, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        """P0-2/P0-3/P1-2: Real QThread batch with locked outer file stays UI-thread-safe and updates Kanban live."""
        monkeypatch.setenv("SSBOM_DISABLE_EXCEL_COM", "1")
        monkeypatch.setattr("src.reporting.form_ssbom_builder.is_unc_path_accessible", lambda *a, **k: False)
        monkeypatch.setattr(QMessageBox, "information", lambda *a, **k: None)

        view = LeaderWorkspaceView(base_dir=tmp_path)
        step1 = view.step1_widget
        step1.model_combo.setCurrentText("VIRGO2")
        step1.machine_table.setRowCount(0)
        for code in ("M_ASYNC1", "M_ASYNC2"):
            step1._add_machine_row(code=code, model_name="VIRGO2")
        step1.sync_state_from_ui()

        for m in view.state.machines:
            m_dir = tmp_path / "VIRGO2" / m.machine_code
            m_dir.mkdir(parents=True, exist_ok=True)
            m.folder_path = m_dir
            _make_plm_xlsx(m_dir / f"PLM_{m.machine_code}.xlsx")
            _make_r3_xls(m_dir / f"R3_{m.machine_code}.xls")
            _make_member_xlsm(m_dir / "Eng1_mecha.xlsm", q2_val="OK", rows=1)

        # Drop an outer PLM file for M_ASYNC1 and simulate Excel lock via PermissionError on copy2
        outer_locked = tmp_path / "VIRGO2" / "PLM_M_ASYNC1_LOCKED.xlsx"
        outer_locked.write_bytes(b"locked_outer")
        orig_copy2 = shutil.copy2

        def _lock_copy2(src: Any, dst: Any, *args: Any, **kwargs: Any) -> Any:
            if "PLM_M_ASYNC1_LOCKED" in str(src):
                raise PermissionError("Locked by Excel")
            return orig_copy2(src, dst, *args, **kwargs)

        monkeypatch.setattr("src.gui.leader_view.shutil.copy2", _lock_copy2)

        step4 = view.step4_widget
        step4.radio_form_modern.setChecked(True)
        step4.sync_machine_combo()
        assert len(step4._kanban_pending_cards) == 2
        assert len(step4._kanban_created_cards) == 0

        # Track EVERY setText call on lbl_bom_status and enforce main UI thread affinity!
        ui_thread = qapp.thread()
        thread_violations: list[str] = []
        status_texts: list[str] = []
        orig_set_text = step4.lbl_bom_status.setText

        def _checked_set_text(txt: str) -> None:
            if QThread.currentThread() != ui_thread:
                thread_violations.append(txt)
            status_texts.append(txt)
            orig_set_text(txt)

        monkeypatch.setattr(step4.lbl_bom_status, "setText", _checked_set_text)

        # Observe live mid-batch Kanban move when M_ASYNC1 finishes before M_ASYNC2
        mid_batch_created_counts: list[int] = []
        orig_meta_slot = step4._on_batch_machine_bom_meta

        def _spy_meta_slot(code: str, out_str: str, sz: int, mt: str) -> None:
            orig_meta_slot(code, out_str, sz, mt)
            mid_batch_created_counts.append(len(step4._kanban_created_cards))

        monkeypatch.setattr(step4, "_on_batch_machine_bom_meta", _spy_meta_slot)

        # Launch real background QThread (run_async=True)
        step4.execute_batch_master_bom(target_codes=["M_ASYNC1", "M_ASYNC2"], run_async=True)
        assert step4._batch_worker is not None

        deadline = time.monotonic() + 15.0
        while (step4._batch_worker is not None or bool(_DETACHED_BATCH_WORKERS)) and time.monotonic() < deadline:
            qapp.processEvents()
            time.sleep(0.02)
        qapp.processEvents()

        assert thread_violations == [], f"Qt widget mutated from worker thread: {thread_violations}"
        assert any("PLM_M_ASYNC1_LOCKED" in s for s in status_texts)
        assert mid_batch_created_counts == [1, 2], f"Expected live incremental card moves, got {mid_batch_created_counts}"
        assert len(step4._kanban_created_cards) == 2
        assert len(step4._kanban_pending_cards) == 0
        assert len(_DETACHED_BATCH_WORKERS) == 0

        # Also verify closing view while a slow BatchMasterBomWorker is running stops cleanly without abort
        import src.gui.leader_view as lv_mod

        started_ev = threading.Event()
        release_ev = threading.Event()

        class _SlowExcelGen:
            def generate_report(self, **kwargs: Any) -> Path:
                started_ev.set()
                release_ev.wait(timeout=2.0)
                out_p: Path = kwargs["output_path"]
                out_p.write_bytes(b"OK")
                return out_p

        monkeypatch.setattr(lv_mod, "ExcelReportGenerator", _SlowExcelGen)
        monkeypatch.setattr(QMessageBox, "question", lambda *a, **k: QMessageBox.StandardButton.Yes)
        step4.execute_batch_master_bom(target_codes=["M_ASYNC1", "M_ASYNC2"], run_async=True)
        assert started_ev.wait(timeout=3.0)
        release_ev.set()
        view.close()
        qapp.processEvents()

    def test_resume_dialog_real_async_scan_and_midflight_cancel(
        self, qapp: QApplication, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        """P1-3: Real async_scan=True in ResumeProjectDialog drops stale results cleanly on close."""
        entered = threading.Event()
        proceed = threading.Event()
        saw_cancel: list[bool] = []

        def _slow_discover(*args: Any, cancel_check: Any = None, **kwargs: Any) -> list[dict[str, Any]]:
            entered.set()
            proceed.wait(timeout=3.0)
            saw_cancel.append(bool(cancel_check and cancel_check()))
            return [
                {
                    "machine_code": "T10C4A2US0",
                    "model_name": "VIRGO2",
                    "stage": "PMT",
                    "folder_path": str(tmp_path / "T10C4A2US0"),
                    "has_artifacts": True,
                }
            ]

        dlg = ResumeProjectDialog(base_dir=tmp_path)
        monkeypatch.setattr("src.gui.leader_view.discover_existing_projects", _slow_discover)
        dlg.refresh_project_list(async_scan=True)
        assert dlg.progress_scan.isHidden() is False
        assert entered.wait(timeout=3.0)

        # Close dialog mid-flight -> generation invalidated & cancel_check flips True
        dlg.close()
        proceed.set()

        deadline = time.monotonic() + 3.0
        while not saw_cancel and time.monotonic() < deadline:
            qapp.processEvents()
            time.sleep(0.02)
        qapp.processEvents()

        assert saw_cancel == [True]
        assert dlg.project_table.rowCount() == 0

    def test_step4_run_async_true_before_kanban_ready_zero_ui_stat(
        self, qapp: QApplication, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        """P1-1: Clicking batch before Kanban cache finishes uses async pre-check (0 safe_is_file on UI thread)."""
        monkeypatch.setenv("SSBOM_DISABLE_EXCEL_COM", "1")
        monkeypatch.setattr("src.reporting.form_ssbom_builder.is_unc_path_accessible", lambda *a, **k: False)
        monkeypatch.setattr(QMessageBox, "information", lambda *a, **k: None)
        monkeypatch.setattr(QMessageBox, "question", lambda *a, **k: QMessageBox.StandardButton.No)

        view = LeaderWorkspaceView(base_dir=tmp_path)
        step1 = view.step1_widget
        step1.model_combo.setCurrentText("VIRGO2")
        step1.machine_table.setRowCount(0)
        for code in ("M_PRE1", "M_PRE2"):
            step1._add_machine_row(code=code, model_name="VIRGO2")
        step1.sync_state_from_ui()
        for m in view.state.machines:
            m_dir = tmp_path / "VIRGO2" / m.machine_code
            m_dir.mkdir(parents=True, exist_ok=True)
            m.folder_path = m_dir
            _make_plm_xlsx(m_dir / f"PLM_{m.machine_code}.xlsx")
            _make_r3_xls(m_dir / f"R3_{m.machine_code}.xls")
            _make_member_xlsm(m_dir / "Eng1_mecha.xlsm", q2_val="OK", rows=1)
        # M_PRE1 already has BOM on disk; Kanban cache is intentionally empty
        (tmp_path / "VIRGO2" / "M_PRE1" / "BOM_M_PRE1.xlsm").write_bytes(b"OLD" * 20)

        step4 = view.step4_widget
        step4.radio_form_modern.setChecked(True)
        step4._kanban_cards_by_code.clear()

        import src.gui.leader_view as lv_mod

        ui_thread = qapp.thread()
        ui_stat_calls: list[str] = []
        orig_safe_is_file = lv_mod.safe_is_file

        def _spy_safe_is_file(p: Any) -> bool:
            if QThread.currentThread() == ui_thread:
                ui_stat_calls.append(str(p))
            return orig_safe_is_file(p)

        monkeypatch.setattr(lv_mod, "safe_is_file", _spy_safe_is_file)

        # Call execute_batch_master_bom(run_async=True) with empty Kanban cache -> ZERO UI-thread safe_is_file!
        step4.execute_batch_master_bom(target_codes=["M_PRE1", "M_PRE2"], run_async=True)
        assert ui_stat_calls == [], f"Unexpected UI-thread safe_is_file calls: {ui_stat_calls}"

        deadline = time.monotonic() + 15.0
        while (
            step4._batch_worker is not None
            or bool(_DETACHED_BATCH_WORKERS)
            or not (tmp_path / "VIRGO2" / "M_PRE2" / "BOM_M_PRE2.xlsm").exists()
        ) and time.monotonic() < deadline:
            qapp.processEvents()
            time.sleep(0.02)
        qapp.processEvents()

        # M_PRE1 was skipped (existing BOM detected in async precheck + user answered No), M_PRE2 created!
        assert (tmp_path / "VIRGO2" / "M_PRE1" / "BOM_M_PRE1.xlsm").read_bytes() == b"OLD" * 20
        assert (tmp_path / "VIRGO2" / "M_PRE2" / "BOM_M_PRE2.xlsm").exists()
        view.close()

    def test_step3_override_preserved_on_rescan_and_picker_theme_disconnect(
        self, qapp: QApplication, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        """P1-4: Rescanning Step 3 preserves leader-confirmed override; picker updates & disconnects theme."""
        from src.gui.leader_view import get_theme_manager

        monkeypatch.setattr(QMessageBox, "information", lambda *a, **k: None)
        view = LeaderWorkspaceView(base_dir=tmp_path)
        step1 = view.step1_widget
        step1.model_combo.setCurrentText("VIRGO2")
        step1.machine_table.setRowCount(0)
        step1._add_machine_row(code="M_OVR", model_name="VIRGO2")
        step1.sync_state_from_ui()
        m_dir = tmp_path / "VIRGO2" / "M_OVR"
        m_dir.mkdir(parents=True, exist_ok=True)
        view.state.machines[0].folder_path = m_dir
        _make_member_xlsm(m_dir / "Eng1_mecha.xlsm", q2_val="", rows=4)

        step3 = view.step3_widget
        step3.scan_submissions(async_scan=False)
        assert view.state.step3_completed is False

        ok = step3.execute_consolidation(
            target_codes=["M_OVR"], allow_unconfirmed=True, silent=True, navigate_step4=False
        )
        assert ok is True
        assert view.state.step3_completed is True

        # Clicking Rescan again MUST preserve leader override completion instead of resetting to False
        step3.scan_submissions(async_scan=False)
        assert view.state.step3_completed is True
        view.close()

        # Verify MachineBatchPickerDialog dark/light hint styling & safe closeEvent disconnect
        tm = get_theme_manager()
        dlg = MachineBatchPickerDialog(
            [{"code": "T10C4A2US0", "model": "VIRGO2", "has_plm": True, "has_r3": True, "has_bom": False}]
        )
        dlg._apply_theme("dark")
        assert "#CBD5E1" in dlg.lbl_hint.styleSheet()
        dlg._apply_theme("light")
        assert "#475569" in dlg.lbl_hint.styleSheet()
        dlg.close()
        dlg.deleteLater()
        qapp.processEvents()
        # Emitting theme_changed after close must not raise RuntimeError on deleted widget
        tm.theme_changed.emit("dark")
        tm.theme_changed.emit("light")

