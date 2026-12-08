"""Unit & integration tests for 10-char code sanitization and Iris* Second Source automation."""

from __future__ import annotations

import json
from datetime import date
from pathlib import Path
from typing import Any
from unittest.mock import patch

import openpyxl
import pytest

from src.automation.tc2412.second_source import (
    PreparedSecondSourceBOM,
    ResolvedSecondSourceUnit,
    SecondSourceCandidate,
    extract_level2_subassembly_candidates,
    is_iris_family_model,
    load_second_source_manifest,
    merge_second_sources_into_plm_file,
    parse_substitute_ui_values,
    prepare_second_source_standalone_rows,
    resolve_second_source_bolocbom_model,
    resolve_units_from_sub_map,
    save_second_source_manifest,
    save_standalone_second_source_files,
)
from src.automation.tc2412.standardizer import CANONICAL_14_COLUMNS, write_14_column_workbook
from src.gui.plm_download_dialog import (
    MODE_PLM,
    BOMDownloadItem,
    UnifiedBOMDownloadWorker,
    extract_part_from_name,
    parse_bom_items,
    scan_bom_directory,
)
from src.services.bom_workspace_router import (
    BOMWorkspaceRouter,
    extract_part_code_from_text,
    normalize_10char_part_code,
)

IMAGE2_FOLDER_CODES = [
    ("110C2G2US1", "110C2G2US1"),
    ("110C2G2US1. 13.11", "110C2G2US1"),
    ("110C2G9JP2.9.11", "110C2G9JP2"),
    ("110C2J9JP2.13.11", "110C2J9JP2"),
    ("110C2K2US1.13.11", "110C2K2US1"),
    ("110C2K9JP2.13.11", "110C2K9JP2"),
    ("110C2M2US1", "110C2M2US1"),
    ("110C2R9JP1 9.11", "110C2R9JP1"),
    ("110C2S2US1.13.11", "110C2S2US1"),
]


class Test10CharSanitizationAndDatedFolders:
    """Verify Image 2 dated folder sanitization and workspace router ranking."""

    @pytest.mark.parametrize("raw_code,expected", IMAGE2_FOLDER_CODES)
    def test_normalize_and_extract_all_image2_codes(self, raw_code: str, expected: str) -> None:
        assert normalize_10char_part_code(raw_code) == expected
        assert extract_part_code_from_text(raw_code) == expected
        assert extract_part_from_name(raw_code) == expected

    def test_parse_bom_items_strips_dates_deduplicates_and_keeps_valid_sap_dates(self) -> None:
        pasted = "\n".join(raw for raw, _ in IMAGE2_FOLDER_CODES)
        items = parse_bom_items(pasted)
        # 110C2G2US1 and 110C2G2US1. 13.11 collapse into 1 unique 10-char item
        assert [it.part_number for it in items] == [
            "110C2G2US1",
            "110C2G9JP2",
            "110C2J9JP2",
            "110C2K2US1",
            "110C2K9JP2",
            "110C2M2US1",
            "110C2R9JP1",
            "110C2S2US1",
        ]
        assert all(it.custom_date is None for it in items)

        # Valid SAP date column alongside dated operator prefix still parses SAP date
        with_sap = parse_bom_items("110C2G2US1. 13.11\t2026/11/25\n110C2M2US1 2026-12-01")
        assert [(it.part_number, it.custom_date) for it in with_sap] == [
            ("110C2G2US1", date(2026, 11, 25)),
            ("110C2M2US1", date(2026, 12, 1)),
        ]

    def test_router_prioritizes_active_dated_folder_and_ignores_second_source_dir(self, tmp_path: Path) -> None:
        root = tmp_path / "Iris2024"
        empty_undated = root / "110C2G2US1"
        empty_undated.mkdir(parents=True)

        active_dated = root / "110C2G2US1. 13.11"
        active_dated.mkdir(parents=True)
        (active_dated / "Eng_CTTT.xlsm").write_text("ACTIVE", encoding="utf-8")

        sub_dir = active_dated / "SecondSource"
        sub_dir.mkdir(parents=True)
        (sub_dir / "PLM_3V2XC58030.xlsx").write_text("SUB", encoding="utf-8")

        other_dated = root / "110C2R9JP1 9.11"
        other_dated.mkdir(parents=True)
        (other_dated / "Eng_Mono.xlsm").write_text("MONO", encoding="utf-8")

        router = BOMWorkspaceRouter(max_depth=4)
        resolved = router.resolve_target_folder("110C2G2US1", root)
        assert resolved == active_dated
        assert router.resolve_target_folder("110C2R9JP1", root) == other_dated

        # Direct root as dated folder also resolves
        assert router.resolve_target_folder("110C2G2US1", active_dated) == active_dated

        # SecondSource folder must NEVER appear as a discovered part folder or pollute scan
        discovered = router.discover_machine_folders([root])
        assert "3V2XC58030" not in discovered
        scanned = {s.part_number: s for s in scan_bom_directory(root)}
        assert "110C2G2US1" in scanned
        assert scanned["110C2G2US1"].has_plm is False


def _write_raw_ktct_24col(path: Path) -> Path:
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
        [0, 0, "Parts", "110C2G2US1", None, None, None, "TASKalfa MZ5001ci", None, "01", "Released"] + [None] * 12 + ["u0:t0"],
        [1, 1, "Parts", "3VC2US0010", None, "1.000", "False", "SET ASSY ELEMENTS US", "N1", "01", "Released"] + [None] * 12 + ["u1:t0:t1"],
        [2, 2, "Parts", "302XC00223", "1", "3.000", "False", "P2200 DRUM(H) UNIT PACKING", "N1", "01", "Released"] + [None] * 12 + ["u2:ThidA:LeafA"],
        [3, 3, "Parts", "302XC00229", None, "1.000", "False", "JAPAN DRUM CHILD", "N1", "01", "Released"] + [None] * 12 + ["u3:t3"],
        [2, 2, "Parts", "3V2YP58420", "1", "1.000", "False", "ISU L UNIT", "N1", "01", "Released"] + [None] * 12 + ["u4:ThidISU:LeafISU"],
        [3, 3, "Parts", "3V2YP00001", None, "1.000", "False", "ISU CHILD", "N1", "01", "Released"] + [None] * 12 + ["u5:t5"],
        [2, 2, "Parts", "302XC58500", None, "1.000", "False", "ELEC UNIT", "N1", "01", "Released"] + [None] * 12 + ["u6:ThidElec:LeafElec"],
        [3, 3, "Parts", "302XC01000", None, "1.000", "False", "PWB MAIN", "N1", "01", "Released"] + [None] * 12 + ["u7:t7"],
        [2, 2, "Parts", "302XC99999", None, "1.000", "False", "RING STOPPER", "N1", "01", "Released"] + [None] * 12 + ["u8:ThidLeaf:LeafOnly"],
    ]
    for r in rows:
        ws.append(r)
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)
    wb.close()
    return path


def _write_raw_unit_24col(path: Path, mbc_id: str = "MBC_90486102", unit_name: str = "DRUM(H) UNIT") -> Path:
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
        [0, 0, "Parts", mbc_id, None, None, None, unit_name, None, "01", "Released"] + [None] * 12 + ["ub0"],
        [1, 1, "Parts", "3V2K914A10", None, "2.000", "False", "GEAR DRUM IDLE", "N2", "01", "Released"] + [None] * 12 + ["ub1"],
        [1, 1, "Parts", "302ND11061", None, "1.000", "False", "SHAFT DRUM", "N2", "01", "Released"] + [None] * 12 + ["ub2"],
        [1, 1, "Parts", "302XC94000", None, "1.000", "False", "BOTTLE WASTE", "N2", "01", "Released"] + [None] * 12 + ["ub3"],
        [1, 1, "Parts", "3V2XC01080", None, "1.000", "False", "PWB DRUM ASSY", "N2", "01", "Released"] + [None] * 12 + ["ub4"],
    ]
    for r in rows:
        ws.append(r)
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)
    wb.close()
    return path


class TestIrisSecondSourceAndZeroOverheadGate:
    """Verify Iris* 0-ms model isolation, unit filtering, and scaled Second Source merge."""

    def test_is_iris_family_model_strict_gate(self) -> None:
        for m in ("Iris2024", "IrisPFTW", "Iris PF TW", "IrisPRITER", "Iris PRITER", "Iris2025"):
            assert is_iris_family_model(m) is True
        for m in ("raw", "Virgo", "VIRGO2", "Libra2", "Spica", "Polaris", "Sirius2", "Mebius", "Leo", "", None):
            assert is_iris_family_model(m) is False

    def test_non_iris_worker_incurs_zero_second_source_calls(self, tmp_path: Path) -> None:
        dest = tmp_path / "Virgo"
        bak = dest / "backup_before_virgo_filter"
        _write_raw_ktct_24col(bak / "PLM_110C113NL0.xlsx")

        worker = UnifiedBOMDownloadWorker(
            items=[BOMDownloadItem(part_number="110C113NL0")],
            mode=MODE_PLM,
            tc_account="vn_pe02",
            tc_auto_standardize=True,
            sap_plant="2200",
            sap_bom_usage="pp01",
            sap_alternative="01",
            sap_default_date=date(2026, 11, 18),
            custom_dates_map={},
            dest_dir=dest,
            model_name="Virgo",
            part_model_map={"110C113NL0": "Virgo"},
            apply_bolocbom=False,
            download_iris_second_source=True,
        )

        with patch("src.gui.plm_download_dialog.extract_level2_subassembly_candidates") as m_ext, \
             patch.object(worker, "_prepare_iris_second_source_units") as m_prep:
            worker.run()
            assert m_ext.call_count == 0
            assert m_prep.call_count == 0
        assert (dest / "PLM_110C113NL0.xlsx").is_file()

    def test_candidate_extraction_and_unit_bolocbom_mapping(self, tmp_path: Path) -> None:
        raw_xlsx = _write_raw_ktct_24col(tmp_path / "raw_iris.xlsx")
        candidates = extract_level2_subassembly_candidates(raw_xlsx)
        # Only 302XC00223 qualifies: 3V2YP58420 starts with 3V, ELEC UNIT pruned, RING STOPPER is leaf
        assert [c.parent_part for c in candidates] == ["302XC00223"]
        assert candidates[0].thid_tail == "ThidA/LeafA"
        assert candidates[0].parent_qty == pytest.approx(3.0)

        assert resolve_second_source_bolocbom_model("DLP(H) K UNIT") == "DLPKCAO"
        assert resolve_second_source_bolocbom_model("DLP(H) M UNIT") == "DLPMCAO"
        assert resolve_second_source_bolocbom_model("DLP(H) C UNIT") == "DLPCCAO"
        assert resolve_second_source_bolocbom_model("DLP(H) Y UNIT") == "DLPY"
        assert resolve_second_source_bolocbom_model("LSU(4BEAM) UNIT") == "LSUCAO"
        assert resolve_second_source_bolocbom_model("LSU(2BEAM) UNIT") == "LSUTHAP"
        assert resolve_second_source_bolocbom_model("LSU MONO(4BEAM) UNIT") == "LSU MONO"
        assert resolve_second_source_bolocbom_model("DRUM(H) UNIT") == "DRUMCAO"
        assert resolve_second_source_bolocbom_model("DRUM(H) Y UNIT") == "DRUMYCAO"

        sub_map = {
            "ThidA/LeafA": [
                "MBC_90486102/01;1-3V2XC58010;DRUM(H) UNIT,#NL#"
                "MBC_99999999/01;302ND99999;RING STOPPER,#NL#"
                "MBC_88888888/01;3V2XC01080;PWB DRUM ASSY"
            ]
        }
        units = resolve_units_from_sub_map(candidates, sub_map)
        assert len(units) == 1
        assert units[0].mbc_id == "MBC_90486102"
        assert units[0].revision == "01"
        assert units[0].sub_part_code == "3V2XC58010"
        assert units[0].boloc_model == "DRUMCAO"

    def test_unit_filtering_scaled_3x_merge_idempotency_and_standalone_save(self, tmp_path: Path) -> None:
        raw_unit = _write_raw_unit_24col(tmp_path / "PLM_3V2XC58010_MBC_90486102_01.xlsx")
        unit = ResolvedSecondSourceUnit(
            parent_part="302XC00223",
            parent_name="P2200 DRUM(H) UNIT PACKING",
            parent_qty=3.0,
            mbc_id="MBC_90486102",
            revision="01",
            sub_part_code="3V2XC58010",
            sub_item_name="DRUM(H) UNIT",
            boloc_model="DRUMCAO",
        )

        # Force offline fallback BolocBom rules for DRUMCAO (deletes BOTTLE WASTE & PWB DRUM ASSY)
        with patch("src.core.model_pruner.ModelPruner.get_rules_for_model", return_value=[]):
            rows_14 = prepare_second_source_standalone_rows(
                raw_unit, unit, prune_electrical=True, apply_bolocbom=True
            )

        # Root Item Id normalized to 3V2XC58010; BOTTLE WASTE + PWB DRUM ASSY removed -> header + 3 rows
        ids = [r[3] for r in rows_14[1:]]
        assert ids == ["3V2XC58010", "3V2K914A10", "302ND11061"]

        main_plm = tmp_path / "PLM_110C2G2US1.xlsx"
        base_rows = [
            CANONICAL_14_COLUMNS,
            [1, 0, "Parts", "110C2G2US1", "True", None, None, None, None, None, "TASKalfa MZ5001ci", None, "01", "Released"],
            [2, 1, "Parts", "3VC2US0010", "True", "1.000", None, "False", None, None, "SET ASSY ELEMENTS US", "N1", "01", "Released"],
            [3, 2, "Parts", "302XC00223", "True", "3.000", None, "False", None, None, "P2200 DRUM(H) UNIT PACKING", "N1", "01", "Released"],
        ]
        write_14_column_workbook(base_rows, main_plm)

        prep = PreparedSecondSourceBOM(unit=unit, standalone_rows_14=rows_14, raw_backup_path=raw_unit)
        # Intra-call duplicate prepared_units for the same (parent_part, sub_part_code) must merge only once
        assert merge_second_sources_into_plm_file(main_plm, [prep, prep]) == 1
        # Second merge call must be idempotent
        assert merge_second_sources_into_plm_file(main_plm, [prep]) == 0

        wb = openpyxl.load_workbook(main_plm, read_only=True, data_only=True)
        ws = wb.active
        merged = [list(r)[:14] for r in ws.iter_rows(values_only=True)]
        wb.close()

        assert [(r[0], r[1], r[3], r[5], r[7]) for r in merged[1:]] == [
            (1, 0, "110C2G2US1", None, None),
            (2, 1, "3VC2US0010", "1.000", "False"),
            (3, 2, "302XC00223", "3.000", "False"),
            (4, 2, "3V2XC58010", "3.000", "True"),
            (5, 3, "3V2K914A10", "6.000", "True"),
            (6, 3, "302ND11061", "3.000", "True"),
        ]

        machine_dir = tmp_path / "110C2G2US1. 13.11"
        machine_dir.mkdir()
        saved = save_standalone_second_source_files([prep], machine_dir, tmp_path, "110C2G2US1")
        assert saved == [machine_dir / "SecondSource" / "PLM_3V2XC58010.xlsx"]
        assert saved[0].is_file()

    def test_resolve_sub_map_awbcb_suffix_and_manifest_schema_v2(self, tmp_path: Path) -> None:
        raw_xlsx = _write_raw_ktct_24col(tmp_path / "raw_iris.xlsx")
        candidates = extract_level2_subassembly_candidates(raw_xlsx)
        assert len(candidates) == 1

        # Simulate live Teamcenter UID tail format ending with ",,AWBCB" or "..,,AWBCB"
        for raw_key in ("ThidA/LeafA..,,AWBCB", "ThidA/LeafA,,AWBCB"):
            units = resolve_units_from_sub_map(
                candidates, {raw_key: ["MBC_90486102/01;1-3V2XC58010;DRUM(H) UNIT"]}
            )
            assert len(units) == 1
            assert units[0].sub_part_code == "3V2XC58010"

        # Legacy schema 1 empty manifests must be invalidated and return None
        legacy_manifest = tmp_path / "legacy.second_sources.json"
        legacy_manifest.write_text(json.dumps({"schema": 1, "units": []}), encoding="utf-8")
        assert load_second_source_manifest(legacy_manifest) is None

        # Incomplete schema 2 manifests must also return None
        incomplete_manifest = tmp_path / "incomplete.second_sources.json"
        save_second_source_manifest(incomplete_manifest, units, complete=False)
        assert load_second_source_manifest(incomplete_manifest) is None

        # Valid complete schema 2 manifest must load cleanly
        valid_manifest = tmp_path / "valid.second_sources.json"
        save_second_source_manifest(valid_manifest, units, complete=True)
        loaded = load_second_source_manifest(valid_manifest)
        assert loaded is not None
        assert len(loaded) == 1
        assert loaded[0].mbc_id == "MBC_90486102"
