"""Seamless download+filter must give exactly the same rows as downloading full and filtering separately."""

from __future__ import annotations

import inspect
from datetime import date
from pathlib import Path

import pytest

from src.automation.tc2412.standardizer import standardize_plm_file, write_14_column_workbook
from src.core.model_pruner import ModelPruner
from src.core.models import ModelRule
from src.core.tree_parser import PLMTreeParser
from src.gui import plm_download_dialog as pdd


def _full_bom(path: Path) -> Path:
    rows = [["Home", "Level", "Item Type", "Item Id", "Has Children", "Quantity", "1st Parts", "2nd BOM Flag",
             "Occurrence Effectivities", "Item Revision Project List", "Item Name", "Notice No", "Revision",
             "Item Rev Status"]]
    for lvl, code, name in (
        (0, "T10C4C3NL0", "MACHINE"),
        (1, "3VC4C00001", "SET ASSY ELEMENTS"),
        (2, "3VC4C58270", "ELEC UNIT NL"),
        (3, "302YJ46520", "CONN.CORD ASSY WIFI"),
        (2, "3VC4C20001", "FRAME ASSY"),
        (3, "302YJ00001", "FRAME L"),
        (1, "3VC4C00002", "ACCESSORIES"),
        (2, "3VC4C90001", "FILL UP CONTAINER ASSY"),
        (3, "302ND51015", "INNER CASE"),
    ):
        rows.append([len(rows), lvl, "Parts", code, None, "1.000", None, None, None, None, name, None, "01", "Released"])
    return write_14_column_workbook(rows, path)


def _codes(path: Path) -> list[str]:
    return [n.item_id for n in PLMTreeParser().parse_file(path).flatten()]


def test_worker_never_applies_hidden_mechanical_scope() -> None:
    """Every row removed by the download flow must be removed by a BolocBom rule, nothing else."""
    src = inspect.getsource(pdd.UnifiedBOMDownloadWorker)
    assert "prune_electrical=self.tc_auto_standardize" not in src
    assert src.count("prune_electrical=False") == 4


def test_worker_cached_download_matches_separate_filter(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    part = "T10C4C3NL0"
    dest = tmp_path / "out"
    bak = dest / "backup_before_virgo2_filter"
    bak.mkdir(parents=True)
    raw = _full_bom(bak / f"PLM_{part}.xlsx")

    rules = [ModelRule(item_name="FRAME ASSY")]
    monkeypatch.setattr(ModelPruner, "get_rules_for_model", lambda self, _m: rules)

    separate = tmp_path / "separate.xlsx"
    standardize_plm_file(raw, separate, prune_electrical=False)
    ModelPruner().prune_file(separate, separate, model_name="VIRGO2", create_backup=False)

    worker = pdd.UnifiedBOMDownloadWorker(
        items=pdd.parse_bom_items(part),
        mode="plm",
        tc_account="",
        tc_auto_standardize=True,
        sap_plant="2200",
        sap_bom_usage="pp01",
        sap_alternative="01",
        sap_default_date=date(2026, 1, 1),
        custom_dates_map={},
        dest_dir=dest,
        model_name="VIRGO2",
        part_model_map={part: "VIRGO2"},
        apply_bolocbom=True,
        download_iris_second_source=False,
    )
    monkeypatch.setattr(worker, "_route_downloaded_file", lambda **_k: None)
    worker._process_single_tc_part(part, None, tmp_path / "scratch", "", "", None)

    result = _codes(dest / f"PLM_{part}.xlsx")
    assert result == _codes(separate)
    assert "302YJ46520" in result and "302ND51015" in result  # no rule names them, so they stay
    assert "302YJ00001" not in result  # removed by the FRAME ASSY rule


def test_shared_write_is_reported_as_success_when_cache_copy_fails(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """The user must not be told 'failed' (and retry) when the shared database already has the change."""
    import sqlite3

    from src.core.bom_filter_manager import BOMFilterManager

    mgr = BOMFilterManager(tmp_path / "app", tmp_path / "shared.db")
    monkeypatch.setattr(mgr, "_safe_backup_db", lambda *_a: False)
    calls: list[int] = []

    def _write(_conn: sqlite3.Connection) -> str:
        calls.append(1)
        if len(calls) > 1:
            raise sqlite3.IntegrityError("duplicate")
        return "saved"

    assert mgr._execute_dual_write(_write) == (True, "saved", False)


def test_raw_export_flagging_a_single_part_as_assembly_is_filtered_like_the_standardized_file(tmp_path) -> None:
    """Refiltering the raw backup kept parts Teamcenter calls an assembly although they have no child rows."""
    import openpyxl

    from src.core.model_pruner import ModelPruner, ModelRule

    def write(name: str, header: list, flag_column: list) -> object:
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(header)
        for (level, code, item), flag in zip(parts, flag_column):
            ws.append([level, "Parts", code, flag, 1, item])
        wb.save(tmp_path / name)
        return tmp_path / name

    parts = [(0, "T10C4C3NL0", "MFP"), (1, "302YJ00001", "CASE UNIT"), (2, "302YJ14A20", "SEAL CASE DLP B"), (2, "302YJ14580", "SPRING")]
    raw = write("raw.xlsx", ["Level", "Item Type", "Item Id", "Assembly Indicator", "Quantity", "Item Name"], ["Fixed Assembly"] * 3 + [None])
    std = write("std.xlsx", ["Level", "Item Type", "Item Id", "Has Children", "Quantity", "Item Name"], ["True", "True", "False", "False"])
    rules = [ModelRule(item_name="CASE DLP", match_mode="Part_name")]
    kept = []
    for path in (raw, std):
        ModelPruner().prune_file(path, rules=rules, create_backup=False)
        kept.append([row[2] for row in openpyxl.load_workbook(path).active.iter_rows(min_row=2, values_only=True)])
    assert kept[0] == kept[1] == ["T10C4C3NL0", "302YJ00001", "302YJ14580"]
