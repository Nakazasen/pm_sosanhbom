"""Batch PLM/R3 update: discovery, failure isolation and the one-click dialog."""

from __future__ import annotations

import os
from pathlib import Path
from types import SimpleNamespace

import openpyxl
import pandas as pd
import pytest
from PyQt6.QtCore import Qt
from PyQt6.QtWidgets import QApplication

from src.core.inheritance_engine import InheritanceEngine
from src.gui.bom_batch_update_dialog import COL_CODE, COL_STATUS, BOMBatchUpdateDialog
from src.services.bom_batch_update import BOMUpdateJob, discover_update_jobs, run_update_job


@pytest.fixture(scope="module")
def qapp() -> QApplication:
    return QApplication.instance() or QApplication([])


def _machine(root: Path, code: str, *, new: bool = True) -> Path:
    folder = root / "Spica" / "PMT" / "2026.12" / code
    folder.mkdir(parents=True)
    for name, stamp in ((f"BOM_{code}.xlsx", 2000), (f"PLM_{code}.xlsx", 3000 if new else 1000)):
        openpyxl.Workbook().save(folder / name)
        os.utime(folder / name, (stamp, stamp))
    return folder


def test_discovery_finds_nested_machines_and_flags_new_files(tmp_path: Path) -> None:
    _machine(tmp_path, "T10C0L2US0")
    old = _machine(tmp_path, "T10C0L3US0", new=False)
    archived = old / "capnhat" / "old"
    archived.mkdir(parents=True)
    openpyxl.Workbook().save(archived / "BOM_T10C0L9US0.xlsx")
    openpyxl.Workbook().save(archived / "PLM_T10C0L9US0.xlsx")

    jobs = discover_update_jobs([tmp_path])
    assert [(j.machine_code, j.plm_is_new) for j in jobs] == [("T10C0L2US0", True), ("T10C0L3US0", False)]


def test_plm_failure_does_not_hide_r3_result(tmp_path: Path) -> None:
    def _broken(**_kw: object) -> None:
        raise PermissionError("locked")

    engine = SimpleNamespace(
        update_workbook_with_inheritance=_broken,
        update_r3_in_workbook=lambda **_kw: SimpleNamespace(success=True, message=""),
    )
    job = BOMUpdateJob(tmp_path, tmp_path / "BOM_X.xlsx", tmp_path / "PLM_X.xlsx", tmp_path / "R3_X.xlsx")
    outcome = run_update_job(job, do_plm=True, do_r3=True, engine=engine)
    assert outcome.updated == ["R3"]
    assert outcome.errors and not outcome.ok


def test_one_click_updates_all_and_continues_after_failure(
    qapp: QApplication, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    for code in ("T10C0L2US0", "T10C0L3US0", "T10C0L4US0"):
        _machine(tmp_path, code)
    _machine(tmp_path, "T10C0L5US0", new=False)
    called: list[str] = []

    def _update(self: InheritanceEngine, *, workbook_path: Path, **_kw: object) -> SimpleNamespace:
        called.append(workbook_path.name)
        if "L3" in workbook_path.name:
            raise PermissionError("file open in Excel")
        return SimpleNamespace(success=True, message="")

    monkeypatch.setattr(InheritanceEngine, "update_workbook_with_inheritance", _update)
    dlg = BOMBatchUpdateDialog(root_dir=tmp_path)
    try:
        dlg.start()
        worker = dlg._worker
        assert worker is not None and worker.wait(10_000)
        for _ in range(5):
            qapp.processEvents()
        assert called == ["BOM_T10C0L2US0.xlsx", "BOM_T10C0L3US0.xlsx", "BOM_T10C0L4US0.xlsx"]
        marks = [dlg.table.item(r, COL_STATUS).text()[0] for r in range(3)]
        assert marks == ["✓", "✗", "✓"]
        # Only the failed BOM stays ticked, so the same button retries just that one.
        still = [r for r in range(4) if dlg.table.item(r, COL_CODE).checkState() == Qt.CheckState.Checked]
        assert still == [1]
        assert "T10C0L3US0" in dlg.lbl_status.text()
    finally:
        dlg.done(0)


def test_real_engine_updates_workbook_and_archives_source(tmp_path: Path) -> None:
    folder = tmp_path / "T10C0L2US0"
    folder.mkdir()
    bom, plm = folder / "BOM_T10C0L2US0.xlsx", folder / "PLM_T10C0L2US0.xlsx"
    wb = openpyxl.Workbook()
    wb.active.title = "PLM"
    wb.active.append(["Level", "Item Id", "Item Name", "Quantity"])
    wb.active.append([1, "302FP02010", "OLD", 1])
    wb.save(bom)
    pd.DataFrame([{"level": 1, "item_id": "302FP02010", "item_name": "NEW", "quantity": 2.0}]).to_excel(plm, index=False)

    outcome = run_update_job(BOMUpdateJob(folder, bom, plm), do_plm=True, do_r3=True)
    assert outcome.ok, outcome.errors
    assert not plm.exists()
    assert list((folder / "capnhat" / "old").glob("PLM_T10C0L2US0*"))
