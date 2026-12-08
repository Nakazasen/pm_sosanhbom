"""Unit tests for TC2412 Cm0RemovedLine filtering, duplicate Level resolution,
27-column validation, Fail-Closed inheritance guard, secondary PLM readers,
and hardened Selenium selectors (`ensure_ktct_trong_arrangement`, `click_tc24_expand_below`).
"""

from __future__ import annotations

import logging
import re
from pathlib import Path
from typing import Any
from unittest.mock import MagicMock, patch
import xml.sax.saxutils as saxutils
import zipfile

import openpyxl
import pandas as pd
import pytest

from src.automation.tc2412.client import click_tc24_expand_below
from src.automation.tc2412.second_source import extract_level2_subassembly_candidates
from src.automation.tc2412.standardizer import (
    InvalidPLMExportColumnsError,
    is_valid_raw_plm_excel,
    standardize_plm_file,
    transform_24_to_14_columns,
)
from src.core.inheritance_engine import InheritanceEngine
from src.core.model_pruner import ModelPruner
from src.core.tc2412_bridge import TC2412SheetPLMBridge
from src.core.tc24_roundtrip import (
    TC24RemovedRowsResult,
    _parse_roundtrip_objects,
    extract_tc24_removed_row_indices,
    filter_tc24_removed_dataframe,
    find_header_index_by_priority,
    parse_tc24_level_int,
    resolve_tc24_level_col,
)
from src.core.tree_parser import PLMTreeParser
from src.gui.plm_download_dialog import ensure_ktct_trong_arrangement
from src.reporting.excel_generator import ExcelReportGenerator
from src.reporting.form_ssbom_builder import parse_raw_plm_to_13cols

HEADERS_24: list[str] = [
    "Level", "Level", "Item Type", "Name", "1st parts", "Quantity", "2nd BOM Flag",
    "Parts Text", "Notice No", "Revision", "Release Status", "Unit Of Measure",
    "Date Released", "Is Variant Item", "Assembly Indicator", "Parts Text",
    "Element Effectivities", "Occurrence Name", "Finish Type", "Safety Part",
    "Multibody", "Spare Part", "Technology Intent", "TCUID",
]

HEADERS_27: list[str] = [
    "Level", "ID", "Revision", "Revision Name", "Description", "Reference Designator",
    "Find Number", "Quantity", "Unit Of Measure", "Date Released", "Release Effectivity",
    "Owner", "Group ID", "Last Modifying User", "Assembly Indicator", "Part Required",
    "Is Part Aligned", "Aligned Parts", "Aligned Part Contexts", "Aligned Part Release Status",
    "Design Required", "Is Design Aligned", "Aligned Designs", "Aligned Design Contexts",
    "Aligned Design Release Status", "Release Status", "TCUID",
]


def _make_24_row(
    level_b: int,
    item_id: str,
    parts_text: str,
    uid: str,
    *,
    level_a: Any = None,
    item_type: str = "Parts",
    qty: Any = "1.000",
    flag_2nd: Any = "False",
    notice: Any = None,
    rev: str = "01",
    status: Any = "Released",
    asm_ind: Any = "Fixed Assembly",
    finish_type: Any = "None",
    tech_intent: Any = "In-house Design",
    dup_parts_text: Any = None,
) -> list[Any]:
    return [
        level_a, level_b, item_type, item_id, None, qty, flag_2nd,
        parts_text, notice, rev, status, "Piece",
        None, "False", asm_ind, dup_parts_text,
        None, None, finish_type, "False",
        "False", "True", tech_intent, uid,
    ]


def _build_roundtrip_xml(
    specs: list[dict[str, Any]],
    *,
    starting_row: int = 1,
    blank_obj_level_attr: bool = False,
    doctype_prefix: str = "",
) -> bytes:
    parts = ['<?xml version="1.0" encoding="UTF-8" standalone="no" ?>']
    if doctype_prefix:
        parts.append(doctype_prefix)
    parts.append("<RoundTripExport>")
    for sp in specs:
        otype = saxutils.escape(str(sp.get("type", "BOMLine")))
        uid = saxutils.escape(str(sp.get("uid", "")))
        lvl = sp.get("level", 0)
        lvl_attr = "" if blank_obj_level_attr else saxutils.escape(str(lvl))
        item_id = saxutils.escape(str(sp.get("item_id", "")))
        prop_name_key = sp.get("item_prop", "bl_item_object_name")
        include_bl_level = sp.get("include_bl_level", True)
        parts.append(
            f'<ObjectData IsPackedRow="false" exportedObject="{uid}" '
            f'isPOMObject="false" level="{lvl_attr}" type="{otype}" uid="{uid}">'
        )
        parts.append(
            f'<PropertyData columnName="A" propertyrealName="Level" type="{otype}" uid="{uid}" value=""/>'
        )
        if include_bl_level:
            parts.append(
                f'<PropertyData columnName="B" propertyrealName="bl_level_starting_0" '
                f'type="{otype}" uid="{uid}" value="{saxutils.escape(str(lvl))}"/>'
            )
        parts.append(
            f'<PropertyData columnName="D" propertyrealName="{prop_name_key}" '
            f'type="{otype}" uid="{uid}" value="{item_id}"/>'
        )
        parts.append("</ObjectData>")
    parts.append(f"<startingRow>{starting_row}</startingRow></RoundTripExport>")
    return "".join(parts).encode("utf-8")


def _write_tc24_xlsx(
    path: Path,
    headers: list[Any],
    rows: list[list[Any]],
    xml_bytes: bytes | None = None,
    *,
    xml_member: str = "customXml/item1.xml",
    extra_zip_members: dict[str, bytes] | None = None,
    inject_a1_dimension: bool = False,
    prefix_rows: list[list[Any]] | None = None,
) -> Path:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    for pr in (prefix_rows or []):
        ws.append(pr)
    ws.append(headers)
    for r in rows:
        ws.append(r)
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)
    wb.close()

    if xml_bytes is not None or extra_zip_members or inject_a1_dimension:
        tmp = path.with_suffix(".tmp_tc24.xlsx")
        with zipfile.ZipFile(path, "r") as zin, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                data = zin.read(item.filename)
                if inject_a1_dimension and item.filename.startswith("xl/worksheets/sheet") and item.filename.endswith(".xml"):
                    txt = data.decode("utf-8")
                    txt = re.sub(r'<dimension\s+ref="[^"]+"\s*/>', '<dimension ref="A1"/>', txt)
                    data = txt.encode("utf-8")
                zout.writestr(item, data)
            if extra_zip_members:
                for m_name, m_bytes in extra_zip_members.items():
                    zout.writestr(m_name, m_bytes)
            if xml_bytes is not None:
                zout.writestr(xml_member, xml_bytes)
        tmp.replace(path)
    return path


class TestTC24Cm0RemovedLineFiltering:
    """Core RoundTripExport XML filtering, cascade, security, and unknown-type tests."""

    def test_adjacent_interleaved_replacement_distant_and_has_children(self, tmp_path: Path) -> None:
        rows = [
            _make_24_row(0, "T10C292US1", "110C292US0 MFP 42", "u0", level_a="0", qty=None, status=None),
            _make_24_row(1, "TVC17M3110", "3VC17M3110 DRIVE 42", "u1", level_a="1", rev="04", status=None),
            # Adjacent duplicate (matches real Home 1056/1057 31C2131040 GEAR Z42R-Z33R)
            _make_24_row(2, "31C2131040", "GEAR Z42R-Z33R", "u2_keep", level_a="2", rev="03"),
            _make_24_row(2, "31C2131040", "GEAR Z42R-Z33R", "u2_cm0", level_a="2", rev="03"),
            # Interleaved AB/AB pattern
            _make_24_row(2, "PART_A", "SPRING A", "u3_a_keep", level_a="2"),
            _make_24_row(2, "PART_B", "SPRING B", "u3_b_keep", level_a="2"),
            _make_24_row(2, "PART_A", "SPRING A", "u3_a_cm0", level_a="2"),
            _make_24_row(2, "PART_B", "SPRING B", "u3_b_cm0", level_a="2"),
            # Replacement (removed old part 302RV28070 replaced by 302RV28071)
            _make_24_row(2, "302RV28070", "OLD COLLAR", "u4_old_cm0", level_a="2"),
            _make_24_row(2, "302RV28071", "NEW COLLAR", "u4_new_keep", level_a="2"),
            # Assembly whose ONLY child is Cm0RemovedLine -> Has Children must become False
            _make_24_row(2, "SUB_EMPTY_AFTER", "BRACKET SUB", "u5_parent", level_a="2"),
            _make_24_row(3, "302RV99999", "REMOVED ONLY CHILD", "u5_child_cm0", level_a="3"),
            # Distant duplicate of 31C2131040
            _make_24_row(2, "31C2131040", "GEAR Z42R-Z33R", "u6_distant_cm0", level_a="2", rev="03"),
        ]
        specs = [
            {"type": "BOMLine", "uid": "u0", "level": 0, "item_id": "T10C292US1"},
            {"type": "BOMLine", "uid": "u1", "level": 1, "item_id": "TVC17M3110"},
            {"type": "BOMLine", "uid": "u2_keep", "level": 2, "item_id": "31C2131040"},
            {"type": "Cm0RemovedLine", "uid": "u2_cm0", "level": 2, "item_id": "31C2131040"},
            {"type": "BOMLine", "uid": "u3_a_keep", "level": 2, "item_id": "PART_A"},
            {"type": "BOMLine", "uid": "u3_b_keep", "level": 2, "item_id": "PART_B"},
            {"type": "Cm0RemovedLine", "uid": "u3_a_cm0", "level": 2, "item_id": "PART_A"},
            {"type": "Cm0RemovedLine", "uid": "u3_b_cm0", "level": 2, "item_id": "PART_B"},
            {"type": "Cm0RemovedLine", "uid": "u4_old_cm0", "level": 2, "item_id": "302RV28070"},
            {"type": "BOMLine", "uid": "u4_new_keep", "level": 2, "item_id": "302RV28071"},
            {"type": "BOMLine", "uid": "u5_parent", "level": 2, "item_id": "SUB_EMPTY_AFTER"},
            {"type": "Cm0RemovedLine", "uid": "u5_child_cm0", "level": 3, "item_id": "302RV99999"},
            {"type": "Cm0RemovedLine", "uid": "u6_distant_cm0", "level": 2, "item_id": "31C2131040"},
        ]
        src = _write_tc24_xlsx(tmp_path / "PLM_T10C292US1.xlsx", HEADERS_24, rows, _build_roundtrip_xml(specs))
        out = tmp_path / "out_14.xlsx"

        captured: list[TC24RemovedRowsResult] = []
        orig_c, final_c = standardize_plm_file(
            src,
            out,
            prune_electrical=True,
            validate_item_names=True,
            on_cm0_filtered=captured.append,
        )
        assert orig_c == 14  # 1 header + 13 raw rows
        assert final_c == 8  # 1 header + 7 surviving BOMLine rows
        assert len(captured) == 1
        assert captured[0].match_mode == "tcuid_positional"
        assert len(captured[0].removed_excel_rows) == 6

        wb = openpyxl.load_workbook(out, data_only=True)
        try:
            out_rows = list(wb.active.iter_rows(min_row=2, values_only=True))
        finally:
            wb.close()

        ids = [r[3] for r in out_rows]
        assert ids == [
            "T10C292US1",
            "TVC17M3110",
            "31C2131040",
            "PART_A",
            "PART_B",
            "302RV28071",
            "SUB_EMPTY_AFTER",
        ]
        has_children_by_id = {r[3]: r[4] for r in out_rows}
        assert has_children_by_id["T10C292US1"] == "True"
        assert has_children_by_id["TVC17M3110"] == "True"
        assert has_children_by_id["SUB_EMPTY_AFTER"] == "False"

    def test_subtree_cascade_uses_col_b_when_xml_level_attr_blank(self, tmp_path: Path) -> None:
        rows = [
            _make_24_row(0, "ROOT", "ROOT MACHINE", "u0", level_a=None, qty=None),
            _make_24_row(1, "ASM1", "MAIN ASSY", "u1", level_a=None),
            _make_24_row(2, "REM_SUB", "REMOVED SUBASSY", "u2_rem", level_a=None),
            _make_24_row(3, "ORPHAN_L3", "CHILD L3", "u3", level_a=None),
            _make_24_row(4, "ORPHAN_L4", "GRANDCHILD L4", "u4", level_a=None),
            _make_24_row(2, "KEEP_SIB", "SIBLING L2", "u5", level_a=None),
        ]
        specs = [
            {"type": "BOMLine", "uid": "u0", "level": 0, "item_id": "ROOT"},
            {"type": "BOMLine", "uid": "u1", "level": 1, "item_id": "ASM1"},
            {"type": "Cm0RemovedLine", "uid": "u2_rem", "level": 2, "item_id": "REM_SUB"},
            {"type": "BOMLine", "uid": "u3", "level": 3, "item_id": "ORPHAN_L3"},
            {"type": "BOMLine", "uid": "u4", "level": 4, "item_id": "ORPHAN_L4"},
            {"type": "BOMLine", "uid": "u5", "level": 2, "item_id": "KEEP_SIB"},
        ]
        xml = _build_roundtrip_xml(specs, blank_obj_level_attr=True)
        src = _write_tc24_xlsx(tmp_path / "cascade.xlsx", HEADERS_24, rows, xml)

        res = extract_tc24_removed_row_indices(src)
        assert res.match_mode == "tcuid_positional"
        assert res.cm0_count == 1
        assert res.subtree_cascaded_count == 2
        assert res.removed_excel_rows == {4, 5, 6}

    def test_discovers_item2_xml_and_ignores_item_props(self, tmp_path: Path) -> None:
        rows = [
            _make_24_row(0, "ROOT", "MACHINE", "u0", qty=None),
            _make_24_row(1, "P1", "KEEP", "u1"),
            _make_24_row(1, "P1", "REMOVED", "u2"),
        ]
        specs = [
            {"type": "BOMLine", "uid": "u0", "level": 0, "item_id": "ROOT"},
            {"type": "BOMLine", "uid": "u1", "level": 1, "item_id": "P1"},
            {"type": "Cm0RemovedLine", "uid": "u2", "level": 1, "item_id": "P1"},
        ]
        src = _write_tc24_xlsx(
            tmp_path / "item2.xlsx",
            HEADERS_24,
            rows,
            _build_roundtrip_xml(specs),
            xml_member="customXml/item2.xml",
            extra_zip_members={
                "customXml/item1.xml": b'<?xml version="1.0"?><OtherMetadata/>',
                "customXml/itemProps1.xml": b'<?xml version="1.0"?><ds:datastoreItem/>',
                "customXml/itemProps2.xml": b'<?xml version="1.0"?><RoundTripExport/>',
            },
        )
        res = extract_tc24_removed_row_indices(src)
        assert res.match_mode == "tcuid_positional"
        assert res.removed_excel_rows == {4}

    def test_blocks_doctype_xxe_declaration_fail_closed(self, tmp_path: Path) -> None:
        rows = [
            _make_24_row(0, "ROOT", "MACHINE", "u0", qty=None),
            _make_24_row(1, "P1", "REMOVED", "u1"),
        ]
        specs = [
            {"type": "BOMLine", "uid": "u0", "level": 0, "item_id": "ROOT"},
            {"type": "Cm0RemovedLine", "uid": "u1", "level": 1, "item_id": "P1"},
        ]
        xml = _build_roundtrip_xml(
            specs,
            doctype_prefix='<!DOCTYPE foo [<!ENTITY xxe SYSTEM "file:///etc/passwd">]>',
        )
        src = _write_tc24_xlsx(tmp_path / "xxe.xlsx", HEADERS_24, rows, xml)
        res = extract_tc24_removed_row_indices(src)
        assert res.removed_excel_rows == set()
        assert res.match_mode == "skipped_stale"
        assert res.warning is not None and "DOCTYPE" in res.warning

    def test_unknown_object_types_are_preserved_with_warning(
        self, tmp_path: Path, caplog: pytest.LogCaptureFixture
    ) -> None:
        rows = [
            _make_24_row(0, "ROOT", "MACHINE", "u0", qty=None),
            _make_24_row(1, "ADDED", "ADDED PART", "u1"),
            _make_24_row(1, "MOD", "MODIFIED PART", "u2"),
            _make_24_row(1, "REM", "REMOVED PART", "u3"),
        ]
        specs = [
            {"type": "BOMLine", "uid": "u0", "level": 0, "item_id": "ROOT"},
            {"type": "Cm0AddedLine", "uid": "u1", "level": 1, "item_id": "ADDED"},
            {"type": "Cm0ModifiedLine", "uid": "u2", "level": 1, "item_id": "MOD"},
            {"type": "Cm0RemovedLine", "uid": "u3", "level": 1, "item_id": "REM"},
        ]
        src = _write_tc24_xlsx(tmp_path / "unknown_type.xlsx", HEADERS_24, rows, _build_roundtrip_xml(specs))
        with caplog.at_level(logging.WARNING):
            res = extract_tc24_removed_row_indices(src)
        assert res.removed_excel_rows == {5}  # ONLY Cm0RemovedLine
        assert res.unknown_types == {"Cm0AddedLine": 1, "Cm0ModifiedLine": 1}
        assert any("Cm0AddedLine" in rec.message for rec in caplog.records)

        # Also verify warning fires on fast-path when cm0_count == 0
        specs_no_cm0 = [s for s in specs if s["type"] != "Cm0RemovedLine"]
        src2 = _write_tc24_xlsx(tmp_path / "unknown_only.xlsx", HEADERS_24, rows[:3], _build_roundtrip_xml(specs_no_cm0))
        caplog.clear()
        with caplog.at_level(logging.WARNING):
            res2 = extract_tc24_removed_row_indices(src2)
        assert res2.removed_excel_rows == set()
        assert res2.match_mode == "none"
        assert res2.unknown_types == {"Cm0AddedLine": 1, "Cm0ModifiedLine": 1}
        assert any("Cm0AddedLine" in rec.message for rec in caplog.records)

    def test_spica_pmt_blank_attr_bomlines_never_false_positive(self, tmp_path: Path) -> None:
        rows = [
            _make_24_row(0, "T10C0L2US0", "SPICA MAIN", "u0", qty=None),
            _make_24_row(
                2, "31C0L02450", "PRODUCT DESIGN PART", "u1",
                item_type="Product Design PART",
                asm_ind=None, finish_type=None, tech_intent=None,
            ),
            _make_24_row(
                2, "31C0L09999", "版下", "u2",
                item_type="Molding Origin",
                asm_ind=None, finish_type=None, tech_intent=None,
            ),
        ]
        specs = [
            {"type": "BOMLine", "uid": "u0", "level": 0, "item_id": "T10C0L2US0"},
            {"type": "BOMLine", "uid": "u1", "level": 2, "item_id": "31C0L02450"},
            {"type": "BOMLine", "uid": "u2", "level": 2, "item_id": "31C0L09999"},
        ]
        src = _write_tc24_xlsx(tmp_path / "spica_fp.xlsx", HEADERS_24, rows, _build_roundtrip_xml(specs))
        out = tmp_path / "spica_out.xlsx"
        orig_c, final_c = standardize_plm_file(src, out, prune_electrical=False, validate_item_names=True)
        assert orig_c == 4
        assert final_c == 4

    def test_custom_starting_row_above_header(self, tmp_path: Path) -> None:
        rows = [
            _make_24_row(0, "ROOT", "MACHINE", "u0", qty=None),
            _make_24_row(1, "KEEP", "PART KEEP", "u1"),
            _make_24_row(1, "DROP", "PART DROP", "u2"),
        ]
        specs = [
            {"type": "BOMLine", "uid": "u0", "level": 0, "item_id": "ROOT"},
            {"type": "BOMLine", "uid": "u1", "level": 1, "item_id": "KEEP"},
            {"type": "Cm0RemovedLine", "uid": "u2", "level": 1, "item_id": "DROP"},
        ]
        src = _write_tc24_xlsx(
            tmp_path / "sr3.xlsx",
            HEADERS_24,
            rows,
            _build_roundtrip_xml(specs, starting_row=3),
            prefix_rows=[["Report Title"], ["Exported from TC24"]],
        )
        res = extract_tc24_removed_row_indices(src)
        assert res.match_mode == "tcuid_positional"
        # Row 1-2 title, Row 3 header, Row 4 u0, Row 5 u1, Row 6 u2
        assert res.removed_excel_rows == {6}


class TestStaleCustomXmlAndUidCollisions:
    """Desktop Excel Save stale-XML guards and UID collision safety."""

    def test_trailing_empty_row_trimmed_before_match(self, tmp_path: Path) -> None:
        rows = [
            _make_24_row(0, "T10C0P3NL0", "SPICA ROOT", "u0", qty=None),
            _make_24_row(1, "P_KEEP", "KEEP", "u1"),
            _make_24_row(1, "P_DROP", "DROP", "u2"),
            [None] * 24,  # simulates trailing empty r1110 after desktop Excel save
        ]
        specs = [
            {"type": "BOMLine", "uid": "u0", "level": 0, "item_id": "T10C0P3NL0"},
            {"type": "BOMLine", "uid": "u1", "level": 1, "item_id": "P_KEEP"},
            {"type": "Cm0RemovedLine", "uid": "u2", "level": 1, "item_id": "P_DROP"},
        ]
        src = _write_tc24_xlsx(tmp_path / "trailing_empty.xlsx", HEADERS_24, rows, _build_roundtrip_xml(specs))
        res = extract_tc24_removed_row_indices(src)
        assert res.match_mode == "tcuid_positional"
        assert res.removed_excel_rows == {4}

    def test_missing_tcuid_column_verified_positionally(self, tmp_path: Path) -> None:
        hdr_no_uid = HEADERS_24[:15]
        rows = [
            _make_24_row(0, "T10C0P3NL0", "ROOT", "u0", qty=None)[:15],
            _make_24_row(1, "P_KEEP", "KEEP", "u1")[:15],
            _make_24_row(1, "P_DROP", "DROP", "u2")[:15],
            [None] * 6,  # trailing empty row
        ]
        specs = [
            {"type": "BOMLine", "uid": "u0", "level": 0, "item_id": "T10C0P3NL0"},
            {"type": "BOMLine", "uid": "u1", "level": 1, "item_id": "P_KEEP"},
            {"type": "Cm0RemovedLine", "uid": "u2", "level": 1, "item_id": "P_DROP"},
        ]
        src = _write_tc24_xlsx(
            tmp_path / "no_uid_ok.xlsx",
            hdr_no_uid,
            rows,
            _build_roundtrip_xml(specs, blank_obj_level_attr=True),
        )
        res = extract_tc24_removed_row_indices(src)
        assert res.match_mode == "positional_verified"
        assert res.removed_excel_rows == {4}

    def test_missing_tcuid_column_mismatched_fails_closed(self, tmp_path: Path) -> None:
        hdr_no_uid = HEADERS_24[:15]
        # User swapped row 2 and row 3 in Excel without updating customXml
        rows = [
            _make_24_row(0, "T10C0P3NL0", "ROOT", "u0", qty=None)[:15],
            _make_24_row(1, "P_DROP", "DROP", "u2")[:15],
            _make_24_row(1, "P_KEEP", "KEEP", "u1")[:15],
        ]
        specs = [
            {"type": "BOMLine", "uid": "u0", "level": 0, "item_id": "T10C0P3NL0"},
            {"type": "BOMLine", "uid": "u1", "level": 1, "item_id": "P_KEEP"},
            {"type": "Cm0RemovedLine", "uid": "u2", "level": 1, "item_id": "P_DROP"},
        ]
        src = _write_tc24_xlsx(tmp_path / "no_uid_swapped.xlsx", hdr_no_uid, rows, _build_roundtrip_xml(specs))
        res = extract_tc24_removed_row_indices(src)
        assert res.match_mode == "skipped_stale"
        assert res.removed_excel_rows == set()
        assert res.warning is not None

        # Also test row-count shift without TCUID
        src_shift = _write_tc24_xlsx(
            tmp_path / "no_uid_shifted.xlsx",
            hdr_no_uid,
            rows[:2],
            _build_roundtrip_xml(specs),
        )
        res_shift = extract_tc24_removed_row_indices(src_shift)
        assert res_shift.match_mode == "skipped_stale"
        assert res_shift.removed_excel_rows == set()

    def test_blanked_tcuid_column_falls_through_to_tier3(self, tmp_path: Path) -> None:
        rows = [
            _make_24_row(0, "ROOT", "ROOT", None, qty=None),
            _make_24_row(1, "CHANGED_PART", "EDITED", None),
        ]
        specs = [
            {"type": "BOMLine", "uid": "u0", "level": 0, "item_id": "ROOT"},
            {"type": "Cm0RemovedLine", "uid": "u1", "level": 1, "item_id": "ORIG_PART"},
        ]
        src = _write_tc24_xlsx(tmp_path / "blank_uid.xlsx", HEADERS_24, rows, _build_roundtrip_xml(specs))
        res = extract_tc24_removed_row_indices(src)
        assert res.match_mode == "skipped_stale"
        assert res.removed_excel_rows == set()

    def test_uid_collisions_positional_and_shifted_unique_only(self, tmp_path: Path) -> None:
        # 1. Exact alignment with BOMLine-BOMLine AND BOMLine-Cm0RemovedLine UID collision
        rows = [
            _make_24_row(0, "ROOT", "ROOT", "u0", qty=None),
            _make_24_row(1, "SHARED_A", "SHARED 1", "dup_bom_uid"),
            _make_24_row(1, "SHARED_A", "SHARED 2", "dup_bom_uid"),
            _make_24_row(1, "MIXED", "MIXED LIVE", "mixed_uid"),
            _make_24_row(1, "MIXED", "MIXED REMOVED", "mixed_uid"),
            _make_24_row(1, "PURE_REM", "PURE REMOVED", "pure_cm0_uid"),
        ]
        specs = [
            {"type": "BOMLine", "uid": "u0", "level": 0, "item_id": "ROOT"},
            {"type": "BOMLine", "uid": "dup_bom_uid", "level": 1, "item_id": "SHARED_A"},
            {"type": "BOMLine", "uid": "dup_bom_uid", "level": 1, "item_id": "SHARED_A"},
            {"type": "BOMLine", "uid": "mixed_uid", "level": 1, "item_id": "MIXED"},
            {"type": "Cm0RemovedLine", "uid": "mixed_uid", "level": 1, "item_id": "MIXED"},
            {"type": "Cm0RemovedLine", "uid": "pure_cm0_uid", "level": 1, "item_id": "PURE_REM"},
        ]
        src_exact = _write_tc24_xlsx(tmp_path / "uid_exact.xlsx", HEADERS_24, rows, _build_roundtrip_xml(specs))
        res_exact = extract_tc24_removed_row_indices(src_exact)
        assert res_exact.match_mode == "tcuid_positional"
        # Keeps both dup_bom_uid (rows 3,4) and live mixed_uid (row 5); removes rows 6 and 7
        assert res_exact.removed_excel_rows == {6, 7}

        # 2. Shifted sheet (user inserted a manual row at top) -> Tier 2 tcuid_unique_only
        shifted_rows = [
            _make_24_row(0, "ROOT", "ROOT", "u0", qty=None),
            _make_24_row(1, "MANUAL_ROW", "INSERTED", "manual_uid"),
            *rows[1:],
        ]
        src_shifted = _write_tc24_xlsx(tmp_path / "uid_shifted.xlsx", HEADERS_24, shifted_rows, _build_roundtrip_xml(specs))
        res_shifted = extract_tc24_removed_row_indices(src_shifted)
        assert res_shifted.match_mode == "tcuid_unique_only"
        # MUST NOT remove mixed_uid (collides with BOMLine); ONLY removes pure_cm0_uid (now row 8)
        assert res_shifted.removed_excel_rows == {8}
        assert res_shifted.warning is not None


class TestDuplicateLevelAndTreePruning:
    """Duplicate ('Level', 'Level') header resolution, tree parsing, ModelPruner, and Fail-Closed guard."""

    def test_resolve_tc24_level_col_variants(self) -> None:
        # Col A all None, Col B integer -> Col B (1)
        assert resolve_tc24_level_col(["Level", "Level", "Name"], [[None, 0, "R"], [None, 1, "C"]]) == 1
        # Tie (both valid ints) -> prefer later Col B (1)
        assert resolve_tc24_level_col(["Level", "Level", "Name"], [["0", 0, "R"], ["1", 1, "C"]]) == 1
        # Col A valid, Col B all None -> Col A (0)
        assert resolve_tc24_level_col(["Level", "Level", "Name"], [[0, None, "R"], [1, None, "C"]]) == 0
        # Pandas renamed duplicate ('Level', 'Level.1') with NaN in Col A
        assert resolve_tc24_level_col(["Level", "Level.1", "Name"], [[float("nan"), 0, "R"], [float("nan"), 2, "C"]]) == 1

    def test_duplicate_level_none_col_a_end_to_end_and_model_pruner(self, tmp_path: Path) -> None:
        rows = [
            _make_24_row(0, "T10C2B3NL1", "110C2B3NL0 MFP 42", "u0", level_a=None, qty=None),
            _make_24_row(1, "TVC17M2430", "SET ASSY", "u1", level_a=None),
            _make_24_row(2, "302LV10010", "LIVE SUB", "u2", level_a=None),
            _make_24_row(3, "302LV31480", "DEEP PART L3", "u3", level_a=None),
            _make_24_row(2, "302LV10010", "REMOVED DUP", "u2_cm0", level_a=None),
            _make_24_row(2, "302LV10020", "AFTER REMOVED", "u4", level_a=None),
        ]
        specs = [
            {"type": "BOMLine", "uid": "u0", "level": 0, "item_id": "T10C2B3NL1"},
            {"type": "BOMLine", "uid": "u1", "level": 1, "item_id": "TVC17M2430"},
            {"type": "BOMLine", "uid": "u2", "level": 2, "item_id": "302LV10010"},
            {"type": "BOMLine", "uid": "u3", "level": 3, "item_id": "302LV31480"},
            {"type": "Cm0RemovedLine", "uid": "u2_cm0", "level": 2, "item_id": "302LV10010"},
            {"type": "BOMLine", "uid": "u4", "level": 2, "item_id": "302LV10020"},
        ]
        src = _write_tc24_xlsx(
            tmp_path / "PLM_T10C2B3NL1.xlsx",
            HEADERS_24,
            rows,
            _build_roundtrip_xml(specs, blank_obj_level_attr=True),
        )

        # 1. Standardizer preserves levels (0,1,2,3,2) and Has Children
        std_out = tmp_path / "std_14.xlsx"
        orig_c, final_c = standardize_plm_file(src, std_out, prune_electrical=False, validate_item_names=True)
        assert (orig_c, final_c) == (7, 6)
        wb_std = openpyxl.load_workbook(std_out, data_only=True)
        try:
            std_rows = list(wb_std.active.iter_rows(min_row=2, values_only=True))
        finally:
            wb_std.close()
        assert [r[1] for r in std_rows] == [0, 1, 2, 3, 2]
        assert [r[4] for r in std_rows] == ["True", "True", "True", "False", "False"]

        # 2. PLMTreeParser parses full tree, skips row 6 (Cm0RemovedLine), preserves original row_index (row 7 for u4)
        tree = PLMTreeParser().parse_excel(src)
        flat = tree.flatten()
        assert [(n.level, n.item_id, n.row_index) for n in flat] == [
            (0, "T10C2B3NL1", 2),
            (1, "TVC17M2430", 3),
            (2, "302LV10010", 4),
            (3, "302LV31480", 5),
            (2, "302LV10020", 7),
        ]

        # 3. PLMTreeParser.parse_dataframe handles pandas ('Level', 'Level.1')
        df_raw = pd.read_excel(src)
        df_filtered, df_res = filter_tc24_removed_dataframe(src, df_raw)
        assert df_res.removed_excel_rows == {6}
        tree_df = PLMTreeParser().parse_dataframe(df_filtered)
        assert [n.level for n in tree_df.flatten()] == [0, 1, 2, 3, 2]

        # 4. ModelPruner.prune_file removes row 6 (Cm0RemovedLine) cleanly without row drift
        pruned_out = tmp_path / "pruned.xlsx"
        ModelPruner().prune_file(src, pruned_out, rules=[])
        wb_p = openpyxl.load_workbook(pruned_out, data_only=True)
        try:
            kept_uids = [r[23] for r in wb_p.active.iter_rows(min_row=2, values_only=True)]
        finally:
            wb_p.close()
        assert kept_uids == ["u0", "u1", "u2", "u3", "u4"]

        # 5. second_source.extract_level2_subassembly_candidates resolves Col B and ignores Cm0RemovedLine
        cands = extract_level2_subassembly_candidates(src)
        assert [c.parent_part for c in cands] == ["302LV10010"]
        assert cands[0].tcuid == "u2"

    def test_inheritance_engine_fail_closed_on_empty_plm_and_fallback_filter(
        self, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        monkeypatch.setenv("SSBOM_DISABLE_EXCEL_COM", "1")
        master = tmp_path / "BOM_T10C2B3NL1.xlsm"
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "PLM"
        ws.append([
            "Level", "Item Type", "Item Id", "Has Children", "Quantity",
            "1st Parts", "2nd BOM Flag", "Occ Eff", "Proj", "Item Name",
            "Notice No", "Revision", "Item Rev Status", "Home",
            "Giai thich", "Phu trach", "Quan ly", "PART CODE", "Q.TY",
        ])
        ws.append([0, "Parts", "T10C2B3NL1", "True", 1, "", "", "", "", "EXISTING ROOT", "", "14", "", 1, "keep note", "An", "OK", "", ""])
        wb.save(master)
        wb.close()

        raw_empty = tmp_path / "PLM_empty.xlsx"
        wb_e = openpyxl.Workbook()
        ws_e = wb_e.active
        ws_e.append(["Level", "Item Id", "Item Name"])
        wb_e.save(raw_empty)
        wb_e.close()

        archive_dir = tmp_path / "capnhat" / "old"
        engine = InheritanceEngine()

        with pytest.raises(ValueError, match="0"):
            engine.update_workbook_with_inheritance(
                master, raw_empty, archive_dir=archive_dir, source_raw_file=raw_empty
            )

        # Source file MUST NOT be archived, and existing PLM sheet MUST remain untouched
        assert raw_empty.exists()
        assert not archive_dir.exists() or not list(archive_dir.glob("*"))
        wb_chk = openpyxl.load_workbook(master, data_only=True)
        try:
            assert wb_chk.sheetnames == ["PLM"]
            assert wb_chk["PLM"].cell(row=2, column=3).value == "T10C2B3NL1"
            assert wb_chk["PLM"].cell(row=2, column=15).value == "keep note"
        finally:
            wb_chk.close()

        # Also test empty DataFrame directly
        with pytest.raises(ValueError, match="0"):
            engine.update_workbook_with_inheritance(master, pd.DataFrame(), archive_dir=archive_dir)

        # Fallback pd.read_excel path filters Cm0RemovedLine AND normalizes raw TC24 headers/annotations
        rows = [
            _make_24_row(0, "T10C2B3NL1", "ROOT NAME", "u0", level_a=None, qty=1, rev="15"),
            _make_24_row(2, "KEEP_P", "KEEP NAME", "u1", level_a=None, qty=3, rev="02"),
            _make_24_row(2, "DROP_P", "DROP NAME", "u2_cm0", level_a=None, qty=3, rev="02"),
        ]
        specs = [
            {"type": "BOMLine", "uid": "u0", "level": 0, "item_id": "T10C2B3NL1"},
            {"type": "BOMLine", "uid": "u1", "level": 2, "item_id": "KEEP_P"},
            {"type": "Cm0RemovedLine", "uid": "u2_cm0", "level": 2, "item_id": "DROP_P"},
        ]
        raw_fb = _write_tc24_xlsx(tmp_path / "PLM_fb.xlsx", HEADERS_24, rows, _build_roundtrip_xml(specs))
        with patch("src.core.tree_parser.parse_plm_excel", side_effect=RuntimeError("forced fallback")):
            summary = engine.update_workbook_with_inheritance(
                master, raw_fb, archive_dir=archive_dir, source_raw_file=raw_fb
            )
        assert summary.total_new_parts == 2
        assert summary.inherited_count == 1
        wb_fb = openpyxl.load_workbook(master, data_only=False)
        try:
            ws_fb = wb_fb["PLM"]
            assert ws_fb.cell(row=2, column=1).value == 0
            assert ws_fb.cell(row=2, column=3).value == "T10C2B3NL1"
            assert ws_fb.cell(row=2, column=10).value == "ROOT NAME"
            assert str(ws_fb.cell(row=2, column=12).value) == "15"
            assert ws_fb.cell(row=2, column=15).value == "keep note"
            assert ws_fb.cell(row=2, column=16).value == "An"
            assert ws_fb.cell(row=2, column=17).value == "OK"
            assert ws_fb.cell(row=3, column=1).value == 2
            assert ws_fb.cell(row=3, column=3).value == "KEEP_P"
            assert ws_fb.cell(row=3, column=5).value == 3
            assert ws_fb.cell(row=3, column=10).value == "KEEP NAME"
            assert ws_fb.cell(row=4, column=3).value is None
        finally:
            wb_fb.close()

        # Fail-Closed if fallback DataFrame has zero non-empty item_id values
        bogus_df = pd.DataFrame([{"foo": "bar"}, {"foo": "baz"}])
        with pytest.raises(ValueError, match="0"):
            engine.update_workbook_with_inheritance(master, bogus_df, archive_dir=archive_dir)


class TestDefault27ColValidationAndPriority:
    """27-column default AW export header priority and CBC_/MBC_ rejection."""

    def test_header_priority_revision_name_beats_leftmost_id(self) -> None:
        idx = find_header_index_by_priority(
            HEADERS_27,
            ("item id", "part number", "parts no", "revision name", "name", "id"),
        )
        assert idx == 3  # 'Revision Name', NOT 1 ('ID')

        raw_rows = [
            HEADERS_27,
            ["0", "MBC_00009337", "14", "T10C2B3NL1", "VIRGO MAIN MACHINE"] + [None] * 20 + ["Released", "u0"],
            ["1", "MBC_00009106", "02", "3VC17M0010", "SET ASSY ELEMENTS"] + [None] * 20 + ["Released", "u1"],
        ]
        rows_14 = transform_24_to_14_columns(raw_rows, prune_electrical=False)
        assert rows_14[1][3] == "T10C2B3NL1"
        assert rows_14[2][3] == "3VC17M0010"
        assert rows_14[1][10] == "VIRGO MAIN MACHINE"

    def test_27col_cbc_internal_codes_rejected_but_real_names_accepted(self, tmp_path: Path) -> None:
        # Case A: All descriptions are CBC_/MBC_ internal TC codes
        rows_all_cbc = [
            ["0", "MBC_00009337", "14", "T10C2B3NL1", None] + [None] * 20 + ["Released", "u0"],
            ["1", "MBC_00009106", "01", "302LV00001", "CBC_90013003"] + [None] * 20 + ["Released", "u1"],
            ["1", "MBC_00009107", "01", "302LV00002", "MBC_00109513"] + [None] * 20 + ["Released", "u2"],
        ]
        p_all = _write_tc24_xlsx(tmp_path / "bad_27_all_cbc.xlsx", HEADERS_27, rows_all_cbc)
        assert is_valid_raw_plm_excel(p_all) is False
        with pytest.raises(InvalidPLMExportColumnsError):
            standardize_plm_file(p_all, tmp_path / "out_a.xlsx", validate_item_names=True)

        # Case B: Dominant CBC_/CBA_ internal codes + sparse vendor note (reproduces real PLM_T10C2B3NL1.xlsx)
        rows_mixed = [
            ["0", "MBC_00009337", "14", "T10C2B3NL1", None] + [None] * 20 + ["Released", "u0"],
            *[
                ["1", f"MBC_00009{i:03d}", "01", f"302LV00{i:03d}", f"CBC_90013{i:03d}"] + [None] * 20 + ["Released", f"u{i}"]
                for i in range(1, 12)
            ],
            ["1", "MBC_00009999", "01", "7YZ0000001", "KOA:RK73H1ETTD1003F"] + [None] * 20 + ["Released", "u99"],
        ]
        p_mixed = _write_tc24_xlsx(tmp_path / "bad_27_mixed_cbc.xlsx", HEADERS_27, rows_mixed)
        assert is_valid_raw_plm_excel(p_mixed) is False
        with pytest.raises(InvalidPLMExportColumnsError):
            standardize_plm_file(p_mixed, tmp_path / "out_b.xlsx", validate_item_names=True)

        # Case C: Valid 27-column file with real human part names (like test_bom_visual_builder.py)
        rows_real = [
            ["0", "MBC_001", "01", "110C2K2US0", "VIRGO MAIN MACHINE"] + [None] * 20 + ["Released", "u0"],
            ["1", "MBC_002", "01", "3VC2KP0020", "SET ASSY ELEMENTS US"] + [None] * 20 + ["Released", "u1"],
        ]
        p_real = _write_tc24_xlsx(tmp_path / "ok_27_real.xlsx", HEADERS_27, rows_real)
        assert is_valid_raw_plm_excel(p_real) is True
        orig_c, final_c = standardize_plm_file(p_real, tmp_path / "out_real.xlsx", validate_item_names=True)
        assert (orig_c, final_c) == (3, 3)


class TestSecondaryPlmReaders:
    """form_ssbom_builder, tc2412_bridge, and ExcelReportGenerator fallback paths."""

    def test_form_ssbom_builder_reads_24col_a1_dimension_and_filters_cm0(self, tmp_path: Path) -> None:
        rows = [
            _make_24_row(0, "T10C172US1", "110C172US0 MFP 42", "u0", level_a=None, qty=None, rev="14"),
            _make_24_row(1, "31C1731040", "GEAR Z113L-Z67R", "u1_keep", level_a=None, qty="2.000", rev="03"),
            _make_24_row(1, "31C1731040", "GEAR Z113L-Z67R", "u1_cm0", level_a=None, qty="2.000", rev="03"),
            [None] * 24,
        ]
        specs = [
            {"type": "BOMLine", "uid": "u0", "level": 0, "item_id": "T10C172US1"},
            {"type": "BOMLine", "uid": "u1_keep", "level": 1, "item_id": "31C1731040"},
            {"type": "Cm0RemovedLine", "uid": "u1_cm0", "level": 1, "item_id": "31C1731040"},
        ]
        src = _write_tc24_xlsx(
            tmp_path / "raw_24_a1.xlsx",
            HEADERS_24,
            rows,
            _build_roundtrip_xml(specs),
            inject_a1_dimension=True,
        )
        rows_13 = parse_raw_plm_to_13cols(src)
        assert len(rows_13) == 2
        assert rows_13[0][0] == 0
        assert rows_13[0][2] == "T10C172US1"
        assert rows_13[0][9] == "110C172US0 MFP 42"
        assert rows_13[1][0] == 1
        assert rows_13[1][2] == "31C1731040"
        assert rows_13[1][9] == "GEAR Z113L-Z67R"

    def test_tc2412_bridge_preserves_parts_text_filters_cm0_and_clears_stale_rows(
        self, tmp_path: Path
    ) -> None:
        # Target workbook pre-populated with 5 old rows + PivotTable marker in T:U
        tgt = tmp_path / "BOM_master.xlsx"
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "PLM"
        ws.append(TC2412SheetPLMBridge.SHEET_PLM_COLUMNS)
        for r_idx in range(2, 7):
            ws.cell(row=r_idx, column=1, value=1)
            ws.cell(row=r_idx, column=3, value=f"OLD_PART_{r_idx}")
            ws.cell(row=r_idx, column=18, value=f'=IF(C{r_idx}="","",C{r_idx})')
            ws.cell(row=r_idx, column=19, value=f'=IF(E{r_idx}="","",E{r_idx})')
            ws.cell(row=r_idx, column=20, value=f"PIVOT_T_{r_idx}")
            ws.cell(row=r_idx, column=21, value=r_idx * 10)
        wb.save(tgt)
        wb.close()

        # Source 24-col with duplicate 'Parts Text' (Col P = '') and duplicate 'Level' (Col A = None)
        rows = [
            _make_24_row(0, "T10C172US1", "110C172US0 MFP 42", "u0", level_a=None, dup_parts_text=""),
            _make_24_row(2, "31C2131040", "GEAR Z42R-Z33R", "u1", level_a=None, dup_parts_text=None),
            _make_24_row(2, "31C2131040", "GEAR Z42R-Z33R", "u2_cm0", level_a=None, dup_parts_text=""),
        ]
        specs = [
            {"type": "BOMLine", "uid": "u0", "level": 0, "item_id": "T10C172US1"},
            {"type": "BOMLine", "uid": "u1", "level": 2, "item_id": "31C2131040"},
            {"type": "Cm0RemovedLine", "uid": "u2_cm0", "level": 2, "item_id": "31C2131040"},
        ]
        src = _write_tc24_xlsx(tmp_path / "src_24.xlsx", HEADERS_24, rows, _build_roundtrip_xml(specs))

        TC2412SheetPLMBridge.update_workbook_sheet_plm(tgt, src, backup=False)

        wb_out = openpyxl.load_workbook(tgt, data_only=False)
        try:
            ws_out = wb_out["PLM"]
            # Rows 2..3 populated accurately without Col P overwriting Col H
            assert ws_out.cell(row=2, column=1).value == 0
            assert ws_out.cell(row=2, column=3).value == "T10C172US1"
            assert ws_out.cell(row=2, column=10).value == "110C172US0 MFP 42"
            assert ws_out.cell(row=3, column=1).value == 2
            assert ws_out.cell(row=3, column=3).value == "31C2131040"
            assert ws_out.cell(row=3, column=10).value == "GEAR Z42R-Z33R"
            # Rows 4..6 cleared in A..N and R..S
            for stale_r in (4, 5, 6):
                assert ws_out.cell(row=stale_r, column=1).value is None
                assert ws_out.cell(row=stale_r, column=3).value is None
                assert ws_out.cell(row=stale_r, column=18).value is None
                assert ws_out.cell(row=stale_r, column=19).value is None
                # Pivot columns T:U preserved untouched!
                assert ws_out.cell(row=stale_r, column=20).value == f"PIVOT_T_{stale_r}"
                assert ws_out.cell(row=stale_r, column=21).value == stale_r * 10
        finally:
            wb_out.close()

    def test_excel_generator_fallback_filters_cm0(self, tmp_path: Path) -> None:
        rows = [
            _make_24_row(0, "ROOT", "ROOT", "u0", qty=1),
            _make_24_row(1, "KEEP", "KEEP", "u1", qty=1),
            _make_24_row(1, "DROP", "DROP", "u2_cm0", qty=1),
        ]
        specs = [
            {"type": "BOMLine", "uid": "u0", "level": 0, "item_id": "ROOT"},
            {"type": "BOMLine", "uid": "u1", "level": 1, "item_id": "KEEP"},
            {"type": "Cm0RemovedLine", "uid": "u2_cm0", "level": 1, "item_id": "DROP"},
        ]
        src = _write_tc24_xlsx(tmp_path / "gen_fb.xlsx", HEADERS_24, rows, _build_roundtrip_xml(specs))
        with patch("src.core.tree_parser.parse_plm_excel", side_effect=RuntimeError("boom")):
            df = ExcelReportGenerator._extract_plm_df(src)
        assert len(df) == 2
        assert list(df["Name"]) == ["ROOT", "KEEP"]


class TestSeleniumHardenedHelpers:
    """Mock WebDriver tests for `ensure_ktct_trong_arrangement` and `click_tc24_expand_below`."""

    @staticmethod
    def _mock_el(
        text: str = "",
        *,
        displayed: bool = True,
        enabled: bool = True,
        tag: str = "li",
        attrs: dict[str, str] | None = None,
        on_click: Any = None,
    ) -> MagicMock:
        el = MagicMock()
        el.text = text
        el.tag_name = tag
        el.is_displayed.return_value = displayed
        el.is_enabled.return_value = enabled
        attr_map = attrs or {}
        el.get_attribute.side_effect = lambda k: attr_map.get(k, "")
        if on_click is not None:
            el.click.side_effect = on_click
        return el

    def test_ensure_ktct_rejects_container_text_false_positive(self) -> None:
        driver = MagicMock()
        driver.find_elements.return_value = []
        panel = MagicMock()
        # Old bug: "KTCT_Trong" in panel.text returned True falsely!
        panel.text = "Template: Custom\nAvailable: Default, KTCT_Trong\nColumns: Level, ID, Revision"
        tmpl_inp = self._mock_el(tag="input", attrs={"value": "Custom"})

        def _panel_find(by: Any, selector: str) -> list[Any]:
            if "Template" in selector:
                return [tmpl_inp]
            return []

        panel.find_elements.side_effect = _panel_find
        with patch("src.gui.plm_download_dialog.time.sleep", return_value=None):
            assert ensure_ktct_trong_arrangement(driver, panel, MagicMock()) is False

    def test_ensure_ktct_clicks_exact_leaf_and_verifies_active_state(self) -> None:
        state = {"active": False}
        driver = MagicMock()
        panel = MagicMock()
        panel.text = "Template: Custom"
        tmpl_inp = self._mock_el(tag="input", attrs={"value": "Custom"})
        arr_btn = self._mock_el("Arrange", tag="button", attrs={"command-id": "Arm0ArrangeViewConfigs"})

        hidden_ktct = self._mock_el("KTCT_Trong", displayed=False, tag="li")
        wrapper_div = self._mock_el("Default\nKTCT_Trong\nOther", displayed=True, tag="div")
        real_ktct = self._mock_el(
            "KTCT_Trong",
            displayed=True,
            tag="li",
            on_click=lambda: state.__setitem__("active", True),
        )
        parts_text_col = self._mock_el("Parts Text", displayed=True, tag="li")

        def _panel_find(by: Any, selector: str) -> list[Any]:
            if "Template" in selector:
                return [tmpl_inp]
            if "Arm0ArrangeViewConfigs" in selector:
                return [arr_btn]
            if selector.startswith("li,"):
                return [parts_text_col] if state["active"] else []
            return []

        def _driver_find(by: Any, selector: str) -> list[Any]:
            if "sw-popup li" in selector:
                assert "div.sw-popup div" not in selector
                return [hidden_ktct, wrapper_div, real_ktct]
            return []

        panel.find_elements.side_effect = _panel_find
        driver.find_elements.side_effect = _driver_find

        with patch("src.gui.plm_download_dialog.time.sleep", return_value=None):
            assert ensure_ktct_trong_arrangement(driver, panel, MagicMock()) is True

        hidden_ktct.click.assert_not_called()
        wrapper_div.click.assert_not_called()
        real_ktct.click.assert_called_once()

        # If click fails to activate KTCT_Trong / Parts Text -> MUST return False for retry
        state["active"] = False
        real_ktct.click.side_effect = None
        with patch("src.gui.plm_download_dialog.time.sleep", return_value=None):
            assert ensure_ktct_trong_arrangement(driver, panel, MagicMock()) is False

    def test_click_tc24_expand_below_selects_root_skips_hidden_and_retries(self) -> None:
        calls: list[str] = []
        attempt_counter = {"open": 0}

        root_row = self._mock_el("T10C172US1", tag="div", on_click=lambda: calls.append("root"))
        exp_btn = self._mock_el(
            "Expand",
            tag="button",
            on_click=lambda: attempt_counter.__setitem__("open", attempt_counter["open"] + 1),
        )
        hidden_below = self._mock_el(
            "Expand Below",
            displayed=False,
            tag="button",
            attrs={"command-id": "Awb0ExpandBelow"},
        )
        disabled_below = self._mock_el(
            "Expand Below",
            displayed=True,
            enabled=False,
            tag="button",
            attrs={"command-id": "Awb0ExpandBelow"},
        )
        container_item = self._mock_el(
            "Expand One Level\nExpand Below\nCollapse Below",
            displayed=True,
            tag="li",
        )
        real_below = self._mock_el(
            "Expand Below",
            displayed=True,
            enabled=True,
            tag="li",
            on_click=lambda: calls.append("expand_below"),
        )

        driver = MagicMock()
        driver.switch_to.active_element = MagicMock()

        def _driver_find(by: Any, selector: str) -> list[Any]:
            assert "div.sw-popup div" not in selector
            if "aw-splm-tableRow" in selector:
                return [root_row]
            if "Awb0ExpandBelow" in selector:
                return [hidden_below, disabled_below]
            if "sw-popup li" in selector:
                # Popup only finishes rendering real item on 2nd dropdown open
                if attempt_counter["open"] >= 2:
                    return [container_item, real_below]
                return [container_item]
            return []

        driver.find_elements.side_effect = _driver_find
        wait = MagicMock()
        wait.until.return_value = exp_btn
        clicked_cb = MagicMock()

        with patch("src.automation.tc2412.client.time.sleep", return_value=None):
            ok = click_tc24_expand_below(
                driver,
                wait,
                expand_wait_sec=0.0,
                max_attempts=3,
                poll_retries=1,
                poll_interval_sec=0.0,
                on_clicked=clicked_cb,
            )

        assert ok is True
        assert calls[0] == "root"
        assert calls[-1] == "expand_below"
        assert attempt_counter["open"] == 2
        hidden_below.click.assert_not_called()
        disabled_below.click.assert_not_called()
        container_item.click.assert_not_called()
        clicked_cb.assert_called_once()

    def test_click_tc24_expand_below_returns_false_when_missing(
        self, caplog: pytest.LogCaptureFixture
    ) -> None:
        driver = MagicMock()
        driver.find_elements.return_value = []
        driver.switch_to.active_element = MagicMock()
        wait = MagicMock()
        wait.until.return_value = self._mock_el("Expand", tag="button")

        with caplog.at_level(logging.WARNING), patch("src.automation.tc2412.client.time.sleep", return_value=None):
            ok = click_tc24_expand_below(
                driver,
                wait,
                expand_wait_sec=0.0,
                max_attempts=2,
                poll_retries=1,
                poll_interval_sec=0.0,
            )

        assert ok is False
        assert any("Awb0ExpandBelow" in rec.message for rec in caplog.records)


class TestReviewRegressionFixes:
    """Adversarial regression tests for hierarchical TCUID cascade, float levels, bridge guard,
    startingRow DataFrame offset, Tier 3 Revision Name, 21-col canonical PLM, MemberView, and Selenium edges.
    """

    def test_tier2_sorted_sheet_cascades_only_by_hierarchical_tcuid(self, tmp_path: Path) -> None:
        # User sorted sheet alphabetically in Excel -> AAA_REM_ASM (L1, A:R) sits before live A:L children,
        # while A:R's true orphan child ZZZ_REM_CHILD (L2, A:R:1) sits at the bottom.
        rows = [
            _make_24_row(0, "ROOT", "MACHINE", "A", qty=None),
            _make_24_row(1, "AAA_REM_ASM", "REMOVED ASM", "A:R"),
            _make_24_row(2, "BBB_LIVE_C1", "LIVE CHILD 1", "A:L:1"),
            _make_24_row(2, "CCC_LIVE_C2", "LIVE CHILD 2", "A:L:2"),
            _make_24_row(1, "MMM_LIVE_ASM", "LIVE ASM", "A:L"),
            _make_24_row(2, "ZZZ_REM_CHILD", "ORPHAN CHILD", "A:R:1"),
        ]
        specs = [
            {"type": "BOMLine", "uid": "A", "level": 0, "item_id": "ROOT"},
            {"type": "Cm0RemovedLine", "uid": "A:R", "level": 1, "item_id": "AAA_REM_ASM"},
            {"type": "BOMLine", "uid": "A:R:1", "level": 2, "item_id": "ZZZ_REM_CHILD"},
            {"type": "BOMLine", "uid": "A:L", "level": 1, "item_id": "MMM_LIVE_ASM"},
            {"type": "BOMLine", "uid": "A:L:1", "level": 2, "item_id": "BBB_LIVE_C1"},
            {"type": "BOMLine", "uid": "A:L:2", "level": 2, "item_id": "CCC_LIVE_C2"},
        ]
        src = _write_tc24_xlsx(tmp_path / "sorted_t2.xlsx", HEADERS_24, rows, _build_roundtrip_xml(specs))
        res = extract_tc24_removed_row_indices(src)
        assert res.match_mode == "tcuid_unique_only"
        # Row 3 (A:R) removed directly; Row 7 (A:R:1) cascaded by TCUID prefix; rows 4,5 (A:L:*) MUST stay!
        assert res.removed_excel_rows == {3, 7}
        assert res.subtree_cascaded_count == 1

    def test_tier1_interleaved_cm0_preserves_sibling_hierarchical_children(self, tmp_path: Path) -> None:
        rows = [
            _make_24_row(0, "ROOT", "MACHINE", "A", qty=None),
            _make_24_row(1, "LIVE_ASM", "LIVE ASM", "A:L"),
            _make_24_row(1, "REM_DUP", "REMOVED DUP", "A:R"),
            _make_24_row(2, "LIVE_CHILD_OF_L", "LIVE CHILD", "A:L:1"),
        ]
        specs = [
            {"type": "BOMLine", "uid": "A", "level": 0, "item_id": "ROOT"},
            {"type": "BOMLine", "uid": "A:L", "level": 1, "item_id": "LIVE_ASM"},
            {"type": "Cm0RemovedLine", "uid": "A:R", "level": 1, "item_id": "REM_DUP"},
            {"type": "BOMLine", "uid": "A:L:1", "level": 2, "item_id": "LIVE_CHILD_OF_L"},
        ]
        src = _write_tc24_xlsx(tmp_path / "interleaved_t1.xlsx", HEADERS_24, rows, _build_roundtrip_xml(specs))
        res = extract_tc24_removed_row_indices(src)
        assert res.match_mode == "tcuid_positional"
        assert res.removed_excel_rows == {4}
        assert res.subtree_cascaded_count == 0

    def test_parse_level_int_rejects_non_integer_float_and_standardizer_handles_float_levels(
        self, tmp_path: Path
    ) -> None:
        assert parse_tc24_level_int(1.5) is None
        assert parse_tc24_level_int("1.5") is None
        assert parse_tc24_level_int(2.0) == 2
        assert parse_tc24_level_int("2.0") == 2

        # Direct in-memory float levels (0.0, 1.0, 2.0, 3.0)
        rows = [
            _make_24_row(0.0, "ROOT", "MACHINE", "A", level_a=None, qty=None),
            _make_24_row(1.0, "ASM1", "SET ASSY", "A:1", level_a=None),
            _make_24_row(2.0, "302LV10010", "MECH SUB", "A:1:1", level_a=None),
            _make_24_row(3.0, "302LV10011", "MECH CHILD", "A:1:1:1", level_a=None),
            _make_24_row(2.0, "302LV58500", "ELEC UNIT", "A:1:2", level_a=None),
            _make_24_row(3.0, "302LV58501", "PCB", "A:1:2:1", level_a=None),
        ]
        in_mem_14 = transform_24_to_14_columns([HEADERS_24, *rows], prune_electrical=True)
        assert [(r[1], r[3], r[4]) for r in in_mem_14[1:]] == [
            (0, "ROOT", "True"),
            (1, "ASM1", "True"),
            (2, "302LV10010", "True"),
            (3, "302LV10011", "False"),
        ]

        # On-disk string float levels ("1.0", "2.0") + persisted blank trailing row (like PLM_T10C0P3NL0 r1110)
        rows_disk = [
            _make_24_row("0.0", "ROOT", "MACHINE", "A", level_a=None, qty=None),
            _make_24_row("1.0", "ASM1", "SET ASSY", "A:1", level_a=None),
            _make_24_row("2.0", "302LV10010", "MECH SUB", "A:1:1", level_a=None),
            _make_24_row("3.0", "302LV10011", "MECH CHILD", "A:1:1:1", level_a=None),
            _make_24_row("2.0", "302LV58500", "ELEC UNIT", "A:1:2", level_a=None),
            _make_24_row("3.0", "302LV58501", "PCB", "A:1:2:1", level_a=None),
            ["   "] + [None] * 23,
        ]
        src = _write_tc24_xlsx(tmp_path / "float_lvls.xlsx", HEADERS_24, rows_disk)
        out = tmp_path / "float_out.xlsx"
        orig_c, final_c = standardize_plm_file(src, out, prune_electrical=True, validate_item_names=True)
        assert orig_c == 8  # header + 6 data + 1 persisted blank trailing row
        assert final_c == 5  # header + 4 surviving mechanical rows (ELEC UNIT + child + blank removed)

        wb = openpyxl.load_workbook(out, data_only=True)
        try:
            out_rows = list(wb.active.iter_rows(min_row=2, values_only=True))
        finally:
            wb.close()
        assert [(r[1], r[3], r[4]) for r in out_rows] == [
            (0, "ROOT", "True"),
            (1, "ASM1", "True"),
            (2, "302LV10010", "True"),
            (3, "302LV10011", "False"),
        ]

        cands = extract_level2_subassembly_candidates(src)
        assert [c.parent_part for c in cands] == ["302LV10010"]

    def test_doctype_after_root_not_blocked_and_namespaced_doctype_blocked(self) -> None:
        xml_ok = (
            b'<?xml version="1.0"?><RoundTripExport><!-- <!DOCTYPE note> -->'
            b'<ObjectData type="BOMLine" uid="u0"/>'
            b'<ObjectData type="Cm0RemovedLine" uid="u1"/>'
            b"<startingRow>1</startingRow></RoundTripExport>"
        )
        objs, sr, unk, warn = _parse_roundtrip_objects(xml_ok)
        assert warn is None
        assert len(objs) == 2
        assert sr == 1 and unk == {}

        xml_bad_ns = (
            b'<?xml version="1.0"?><!DOCTYPE evil><tc:RoundTripExport xmlns:tc="urn:tc">'
            b'<tc:ObjectData type="Cm0RemovedLine" uid="u1"/></tc:RoundTripExport>'
        )
        objs_b, _, _, warn_b = _parse_roundtrip_objects(xml_bad_ns)
        assert objs_b == []
        assert warn_b is not None and "DOCTYPE" in warn_b

    def test_tier3_prefers_bl_rev_object_name_for_revision_name_column(self, tmp_path: Path) -> None:
        hdr_27_no_uid = HEADERS_27[:26]
        rows = [
            [0, "MBC_1", "01", "T10C172US1", "MAIN MACHINE"] + [None] * 20 + ["Released"],
            [1, "MBC_2", "02", "31C2131040", "GEAR Z42R-Z33R"] + [None] * 20 + ["Released"],
        ]
        xml = (
            b'<?xml version="1.0"?><RoundTripExport>'
            b'<ObjectData type="BOMLine" uid="A">'
            b'<PropertyData propertyrealName="bl_level_starting_0" value="0"/>'
            b'<PropertyData propertyrealName="bl_item_object_name" value="LEGACY_ITEM_0"/>'
            b'<PropertyData propertyrealName="bl_rev_object_name" value="T10C172US1"/>'
            b"</ObjectData>"
            b'<ObjectData type="Cm0RemovedLine" uid="A:B">'
            b'<PropertyData propertyrealName="bl_level_starting_0" value="1"/>'
            b'<PropertyData propertyrealName="bl_item_object_name" value="LEGACY_ITEM_1"/>'
            b'<PropertyData propertyrealName="bl_rev_object_name" value="31C2131040"/>'
            b"</ObjectData>"
            b"<startingRow>1</startingRow></RoundTripExport>"
        )
        src = _write_tc24_xlsx(tmp_path / "t3_rev.xlsx", hdr_27_no_uid, rows, xml)
        res = extract_tc24_removed_row_indices(src)
        assert res.match_mode == "positional_verified"
        assert res.removed_excel_rows == {3}

    def test_filter_dataframe_handles_starting_row_with_and_without_header_arg(
        self, tmp_path: Path
    ) -> None:
        rows = [
            _make_24_row(0, "ROOT", "MACHINE", "A", qty=None),
            _make_24_row(1, "KEEP", "PART KEEP", "A:B"),
            _make_24_row(1, "DROP", "PART DROP", "A:C"),
        ]
        specs = [
            {"type": "BOMLine", "uid": "A", "level": 0, "item_id": "ROOT"},
            {"type": "BOMLine", "uid": "A:B", "level": 1, "item_id": "KEEP"},
            {"type": "Cm0RemovedLine", "uid": "A:C", "level": 1, "item_id": "DROP"},
        ]
        src = _write_tc24_xlsx(
            tmp_path / "df_sr3.xlsx",
            HEADERS_24,
            rows,
            _build_roundtrip_xml(specs, starting_row=3),
            prefix_rows=[["Report Title"], ["Generated"]],
        )
        df_default = pd.read_excel(src)
        df_def_f, res_def = filter_tc24_removed_dataframe(src, df_default)
        assert res_def.removed_excel_rows == {6}
        assert len(df_def_f) == len(df_default) - 1

        df_h2 = pd.read_excel(src, header=2)
        df_h2_f, res_h2 = filter_tc24_removed_dataframe(src, df_h2)
        assert res_h2.removed_excel_rows == {6}
        assert list(df_h2_f["Name"]) == ["ROOT", "KEEP"]

    def test_tc2412_bridge_fail_closed_on_empty_source_and_level_alias(self, tmp_path: Path) -> None:
        tgt = tmp_path / "BOM_master.xlsx"
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "PLM"
        ws.append(TC2412SheetPLMBridge.SHEET_PLM_COLUMNS)
        ws.append([0, "Parts", "KEEP_EXISTING", False, 1])
        wb.save(tgt)
        wb.close()

        empty_src = _write_tc24_xlsx(tmp_path / "empty_src.xlsx", HEADERS_24, [])
        with pytest.raises(ValueError, match="0 valid"):
            TC2412SheetPLMBridge.update_workbook_sheet_plm(tgt, empty_src, backup=True)
        # No premature .bak and existing Sheet 'PLM' untouched
        assert not tgt.with_suffix(".xlsx.bak").exists()
        wb_chk = openpyxl.load_workbook(tgt, data_only=True)
        try:
            assert wb_chk["PLM"].cell(row=2, column=3).value == "KEEP_EXISTING"
        finally:
            wb_chk.close()

        # Duplicate mixed alias ('Level', 'BOM Level') where Col A is blank and Col B holds level
        alias_hdr = ["Level", "BOM Level", "Item Type", "Name", "Parts Text", "Quantity", "Revision"]
        alias_src = _write_tc24_xlsx(
            tmp_path / "alias_src.xlsx",
            alias_hdr,
            [[None, 2, "Parts", "31C2131040", "GEAR", 1, "03"]],
        )
        TC2412SheetPLMBridge.update_workbook_sheet_plm(tgt, alias_src, backup=False)
        wb_chk2 = openpyxl.load_workbook(tgt, data_only=True)
        try:
            assert wb_chk2["PLM"].cell(row=2, column=1).value == 2
            assert wb_chk2["PLM"].cell(row=2, column=3).value == "31C2131040"
        finally:
            wb_chk2.close()

    def test_form_ssbom_builder_preserves_21col_canonical_plm_sheet_fields(self, tmp_path: Path) -> None:
        p = tmp_path / "sheet_plm_21col.xlsx"
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append([
            "Level", "Item Type", "Item Id", "Has Children", "Quantity",
            "1st Parts", "2nd BOM Flag", "Occurrence Effectivities", "Item Revision Project List",
            "Item Name", "Notice No", "Revision", "Item Rev Status", "Home",
            "Giai thich", "Phu trach", "Quan ly", "PART CODE", "Q.TY", "Row Labels", "Sum of Q.TY",
        ])
        ws.append([
            0, "Parts", "T10C172US1", "True", 1,
            "1ST_VAL", "False", "EFF_123", "PROJ_LEO",
            "MFP 42", "N001", "14", "Released", 1,
            "", "", "", "T10C172US1", 1, "T10C172US1", 1,
        ])
        wb.save(p)
        wb.close()

        rows_13 = parse_raw_plm_to_13cols(p)
        assert len(rows_13) == 1
        assert rows_13[0][3] == "True"
        assert rows_13[0][5] == "1ST_VAL"
        assert rows_13[0][7] == "EFF_123"
        assert rows_13[0][8] == "PROJ_LEO"

    def test_member_view_auto_discover_and_manual_select_filter_cm0_with_a1_dim(
        self, tmp_path: Path
    ) -> None:
        from src.gui.member_view import MemberWorkspaceView

        rows = [
            _make_24_row(0, "T10C172US1", "MFP 42", "A", level_a=None, qty=1),
            _make_24_row(2, "31C2131040", "GEAR", "A:B", level_a=None, qty=1),
            _make_24_row(2, "31C2131040", "GEAR", "A:C", level_a=None, qty=1),
        ]
        specs = [
            {"type": "BOMLine", "uid": "A", "level": 0, "item_id": "T10C172US1"},
            {"type": "BOMLine", "uid": "A:B", "level": 2, "item_id": "31C2131040"},
            {"type": "Cm0RemovedLine", "uid": "A:C", "level": 2, "item_id": "31C2131040"},
        ]
        plm_file = _write_tc24_xlsx(
            tmp_path / "PLM_T10C172US1.xlsx",
            HEADERS_24,
            rows,
            _build_roundtrip_xml(specs),
            inject_a1_dimension=True,
        )

        stub = MagicMock()
        stub.plm_data = None
        stub.r3_data = None
        stub.base_dir = tmp_path
        MemberWorkspaceView._auto_discover_boms(stub, tmp_path)
        assert stub.plm_data is not None
        assert len(stub.plm_data) == 2
        assert list(stub.plm_data["item_id"]) == ["T10C172US1", "31C2131040"]

        stub2 = MagicMock()
        stub2.plm_data = None
        stub2.r3_data = None
        stub2.base_dir = tmp_path
        with patch(
            "src.gui.member_view.QFileDialog.getOpenFileName",
            side_effect=[(str(plm_file), ""), ("", "")],
        ):
            MemberWorkspaceView._select_reference_files(stub2)
        assert stub2.plm_data is not None
        assert len(stub2.plm_data) == 2
        assert list(stub2.plm_data["item_id"]) == ["T10C172US1", "31C2131040"]

    def test_selenium_aria_disabled_stale_retry_and_unchecked_parts_text(self) -> None:
        from selenium.common.exceptions import StaleElementReferenceException

        # 1. ensure_ktct_trong_arrangement ignores hidden <input value='KTCT_Trong'> and unchecked checkbox
        driver = MagicMock()
        driver.find_elements.return_value = []
        panel = MagicMock()
        panel.text = ""
        hidden_inp = TestSeleniumHardenedHelpers._mock_el(
            tag="input", displayed=False, attrs={"type": "hidden", "value": "KTCT_Trong"}
        )
        unchecked_cb = TestSeleniumHardenedHelpers._mock_el(
            "Parts Text", tag="div", displayed=True, attrs={"role": "checkbox", "aria-checked": "false"}
        )

        def _p_find(by: Any, sel: str) -> list[Any]:
            if sel == "input":
                return [hidden_inp]
            if sel.startswith("li,"):
                return [unchecked_cb]
            return []

        panel.find_elements.side_effect = _p_find
        with patch("src.gui.plm_download_dialog.time.sleep", return_value=None):
            assert ensure_ktct_trong_arrangement(driver, panel, MagicMock()) is False

        # 2. click_tc24_expand_below skips aria-disabled='true', matches .aw-commandId-Awb0ExpandBelow,
        #    and retries cleanly if click + JS fallback both raise StaleElementReferenceException
        state = {"clicks": 0}
        aria_disabled_item = TestSeleniumHardenedHelpers._mock_el(
            "Expand Below", tag="li", displayed=True, enabled=True, attrs={"aria-disabled": "true"}
        )
        stale_item = TestSeleniumHardenedHelpers._mock_el(
            "Expand Below",
            tag="button",
            displayed=True,
            enabled=True,
            attrs={"class": "aw-commandId-Awb0ExpandBelow"},
            on_click=StaleElementReferenceException("stale on attempt 1"),
        )
        good_item = TestSeleniumHardenedHelpers._mock_el(
            "Expand Below",
            tag="button",
            displayed=True,
            enabled=True,
            attrs={"class": "aw-commandId-Awb0ExpandBelow"},
            on_click=lambda: state.__setitem__("clicks", state["clicks"] + 1),
        )
        exp_btn = TestSeleniumHardenedHelpers._mock_el("Expand", tag="button")

        drv = MagicMock()
        drv.switch_to.active_element = MagicMock()
        drv.execute_script.side_effect = StaleElementReferenceException("js stale")
        call_num = {"n": 0}

        def _d_find(by: Any, sel: str) -> list[Any]:
            if "aw-commandId-Awb0ExpandBelow" in sel:
                call_num["n"] += 1
                if call_num["n"] == 1:
                    return [aria_disabled_item, stale_item]
                return [aria_disabled_item, good_item]
            return []

        drv.find_elements.side_effect = _d_find
        wait = MagicMock()
        wait.until.return_value = exp_btn

        with patch("src.automation.tc2412.client.time.sleep", return_value=None):
            ok = click_tc24_expand_below(
                drv, wait, expand_wait_sec=0.0, max_attempts=3, poll_retries=1, poll_interval_sec=0.0
            )
        assert ok is True
        assert state["clicks"] == 1
        aria_disabled_item.click.assert_not_called()

    def test_excel_generator_filters_cm0_when_first_sheet_renamed_to_plm(self, tmp_path: Path) -> None:
        rows = [
            _make_24_row(0, "ROOT", "MACHINE", "A", qty=1),
            _make_24_row(1, "KEEP", "PART KEEP", "A:B", qty=1),
            _make_24_row(1, "DROP", "PART DROP", "A:C", qty=1),
        ]
        specs = [
            {"type": "BOMLine", "uid": "A", "level": 0, "item_id": "ROOT"},
            {"type": "BOMLine", "uid": "A:B", "level": 1, "item_id": "KEEP"},
            {"type": "Cm0RemovedLine", "uid": "A:C", "level": 1, "item_id": "DROP"},
        ]
        p = tmp_path / "sheet1_named_plm.xlsx"
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "PLM"
        ws.append(HEADERS_24)
        for r in rows:
            ws.append(r)
        wb.save(p)
        wb.close()
        tmp = p.with_suffix(".tmp.xlsx")
        with zipfile.ZipFile(p, "r") as zin, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                zout.writestr(item, zin.read(item.filename))
            zout.writestr("customXml/item1.xml", _build_roundtrip_xml(specs))
        tmp.replace(p)

        df = ExcelReportGenerator._extract_plm_df(p)
        assert list(df["Name"]) == ["ROOT", "KEEP"]
