"""Unit tests for FormSsbomTemplateBuilder (PE standard form_ssbom.xlsm builder)."""

from __future__ import annotations

import zipfile
from pathlib import Path

import openpyxl
import pytest

from src.reporting.form_ssbom_builder import (
    DEFAULT_UNC_FORM_SSBOM_PATH,
    FormSsbomBatchSession,
    FormSsbomTemplateBuilder,
    collect_machine_member_payload,
    resolve_form_ssbom_template,
)


def _create_member_workbook(
    path: Path,
    cttt_rows: list[tuple],
    msi_slot_values: dict[int, dict[int, object]] | None = None,
    label_7980_rows: list[tuple] | None = None,
    label_7990_rows: list[tuple] | None = None,
) -> None:
    wb = openpyxl.Workbook()
    ws_cttt = wb.active
    ws_cttt.title = "CTTT"
    ws_cttt["Q2"] = "OK"
    ws_cttt.cell(row=2, column=1, value="SUB")
    ws_cttt.cell(row=2, column=3, value="MÃ LINH KIỆN")
    for idx, row in enumerate(cttt_rows, start=3):
        # row: (sub, page, code, name, qty, explain_col_o)
        ws_cttt.cell(row=idx, column=1, value=row[0])
        ws_cttt.cell(row=idx, column=2, value=row[1])
        ws_cttt.cell(row=idx, column=3, value=row[2])
        ws_cttt.cell(row=idx, column=4, value=row[3])
        ws_cttt.cell(row=idx, column=5, value=row[4])
        if len(row) > 5:
            ws_cttt.cell(row=idx, column=15, value=row[5])

    ws_msi = wb.create_sheet("MSI")
    ws_msi.cell(row=1, column=1, value="MÃ UNIT")
    if msi_slot_values:
        for slot_row, col_map in msi_slot_values.items():
            for col_idx, val in col_map.items():
                ws_msi.cell(row=slot_row, column=col_idx, value=val)

    ws_lbl = wb.create_sheet("Label_7980_7990")
    ws_lbl.cell(row=1, column=1, value="7980")
    ws_lbl.cell(row=1, column=7, value="7990")
    max_lbl = max(len(label_7980_rows or []), len(label_7990_rows or []))
    for offset in range(max_lbl):
        r_idx = 2 + offset
        if label_7980_rows and offset < len(label_7980_rows):
            for c_off, v in enumerate(label_7980_rows[offset], start=1):
                ws_lbl.cell(row=r_idx, column=c_off, value=v)
        if label_7990_rows and offset < len(label_7990_rows):
            for c_off, v in enumerate(label_7990_rows[offset], start=7):
                ws_lbl.cell(row=r_idx, column=c_off, value=v)

    wb.save(path)
    wb.close()


def _create_tc14_plm_xlsx(path: Path, items: list[tuple[int, str, float, str, str]]) -> None:
    """Create 14-column PLM export matching Teamcenter export (A='Home', B='Level', D='Item ID', F='Quantity', M='Item Rev')."""
    wb = openpyxl.Workbook()
    ws = wb.active
    headers = [
        "Home",
        "Level",
        "Item Type",
        "Item ID",
        "Has Children",
        "Quantity",
        "1st Parts",
        "2nd BOM Flag",
        "Occurrence Effectivities",
        "Item Revision Projects List",
        "Item Name",
        "Notice No",
        "Item Rev",
        "Item Rev Status",
    ]
    ws.append(headers)
    for lvl, code, qty, name, rev in items:
        ws.append([
            "",
            str(lvl),
            "Part",
            code,
            "False",
            f"{qty:.3f}",
            "",
            "",
            "",
            "",
            name,
            "",
            rev,
            "Released",
        ])
    wb.save(path)
    wb.close()


def _create_sap_cs12_tsv_xls(path: Path, items: list[tuple[str, str, str, float]], virgo_revlev_col_f: bool = False) -> None:
    """Create SAP CS12 UTF-16LE TSV .xls matching real R3 exports (11 header lines, data at row 12)."""
    lines: list[str] = [
        "Dynamic List Display",
        "",
        "Multilevel BOM",
        *(f"Meta {i}" for i in range(4, 10)),
    ]
    if virgo_revlev_col_f:
        # Virgo CS12 omits 'Asm', so Col F (idx 5) has RevLev, G=MP Ind., H=Desc, I=Bulk, J=Qty -> insert F & delete H lands RevLev in G and Qty in J
        hdr = ["", "Explosion level", "Item Number", "Item cat.", "Component number", "RevLev", "MP Ind.", "Object description", "Bulk", "Qty", "Un"]
        lines.append("\t".join(hdr))
        lines.append("")
        for lvl, comp, rev, qty in items:
            row = ["", lvl, "0010", "L", comp, rev, "", f"DESC_{comp}", "", f"{qty:.3f}", "PC"]
            lines.append("\t".join(row))
    else:
        # Standard CS12: E=Component(5), F=Asm(6), G=RevLev(7), H=MP Ind.(8 - deleted), I->H=Desc, K->J=Quantity
        hdr = ["", "Explosion level", "Item Number", "Item cat.", "Component number", "Asm", "RevLev", "MP Ind.", "Object description", "Bulk", "Quantity", "Un"]
        lines.append("\t".join(hdr))
        lines.append("")
        for lvl, comp, rev, qty in items:
            row = ["", lvl, "0010", "L", comp, "", rev, "", f"DESC_{comp}", "", f"{qty:.3f}", "PC"]
            lines.append("\t".join(row))

    path.write_bytes(("\r\n".join(lines) + "\r\n").encode("utf-16"))


class TestFormSsbomTemplateResolution:
    def test_custom_template_takes_precedence_and_falls_back_to_bundled(
        self, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        monkeypatch.setattr("src.reporting.form_ssbom_builder.is_unc_path_accessible", lambda *a, **k: False)
        bundled = resolve_form_ssbom_template(custom_path=tmp_path / "missing_custom.xlsm")
        assert bundled.is_file()
        assert bundled.name == "form_ssbom.xlsm"

        custom_copy = tmp_path / "my_custom_form.xlsm"
        custom_copy.write_bytes(bundled.read_bytes())
        resolved_custom = resolve_form_ssbom_template(custom_path=custom_copy)
        assert resolved_custom.resolve() == custom_copy.resolve()
        assert "form_ssbom.xlsm" in DEFAULT_UNC_FORM_SSBOM_PATH


class TestMemberPayloadMerging:
    def test_merges_phutrach_and_active_dir_preferring_active_dir(self, tmp_path: Path) -> None:
        m_dir = tmp_path / "T10C2B3NL1"
        phutrach = m_dir / "phutrach"
        phutrach.mkdir(parents=True)

        # Older version of Chinh in phutrach/, newer version in m_dir/, plus Linh only in phutrach/
        _create_member_workbook(
            phutrach / "Chinh_mecha1.1.xlsm",
            cttt_rows=[("FRAME", "01", "302K901010", "OLD_NAME", 1.0, "old note")],
        )
        _create_member_workbook(
            m_dir / "Chinh_mecha1.1.xlsm",
            cttt_rows=[("FRAME", "02", "302K901010", "NEW_NAME", 4.0, "updated note")],
            msi_slot_values={2: {1: "302K993010", 2: "02", 4: "MSI_NOTE"}},
            label_7980_rows=[("FRAME", "03", "79800001", "LBL_7980", 1, "Chinh")],
            label_7990_rows=[("FRAME", "04", "79900002", "LBL_7990", 2, "Chinh")],
        )
        _create_member_workbook(
            phutrach / "Linh_mecha1.xlsm",
            cttt_rows=[("CASSETTE", "01", "302K902020", "CASS_PART", 2.0, "linh note")],
        )

        payload = collect_machine_member_payload("T10C2B3NL1", m_dir)
        by_code = {r["MÃ LINH KIỆN"]: r for r in payload.cttt_rows}
        assert set(by_code.keys()) == {"302K901010", "302K902020"}
        assert by_code["302K901010"]["SỐ LƯỢNG"] == 4.0
        assert by_code["302K901010"]["Giải thích"] == "updated note"
        assert by_code["302K901010"]["PHỤ TRÁCH"] == "Chinh_mecha1.1"
        assert by_code["302K902020"]["PHỤ TRÁCH"] == "Linh_mecha1"
        assert 2 in payload.msi_slots
        assert payload.msi_slots[2][1] == "302K993010"
        assert len(payload.label_7980_rows) == 1
        assert len(payload.label_7990_rows) == 1
        assert payload.label_7990_rows[0][4] == 2  # Col K quantity preserved


class TestFormSsbomHeadlessAndFormat:
    def test_headless_build_preserves_vba_formulas_and_archives_files(
        self, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        monkeypatch.setenv("SSBOM_DISABLE_EXCEL_COM", "1")
        monkeypatch.setattr("src.reporting.form_ssbom_builder.is_unc_path_accessible", lambda *a, **k: False)

        m_dir = tmp_path / "110C1B3LV0"
        m_dir.mkdir(parents=True)

        _create_member_workbook(
            m_dir / "Chinh_mecha1.1.xlsm",
            cttt_rows=[
                ("HONTAI", "01", "302K901010", "BRACKET A", 2.0, "OK explain"),
                ("FUSER", "02", "30391099", "SCREW M3", 4.0, ""),
            ],
            msi_slot_values={3: {1: "302K993050", 2: "01", 4: "OK"}},
            label_7980_rows=[("HONTAI", "01", "302K934010", "LABEL A", 1, "Chinh_mecha1.1")],
            label_7990_rows=[("HONTAI", "02", "302K934020", "LABEL B", 3, "Chinh_mecha1.1")],
        )
        plm_path = m_dir / "PLM_110C1B3LV0.xlsx"
        _create_tc14_plm_xlsx(
            plm_path,
            [
                (1, "302K901010", 2.0, "BRACKET A", "02"),
                (2, "30391099", 4.0, "SCREW M3", "01"),
            ],
        )
        r3_path = m_dir / "R3_110C1B3LV0.xls"
        _create_sap_cs12_tsv_xls(
            r3_path,
            [
                (".1", "302K901010", "02", 2.0),
                ("..2", "30391099", "01", 4.0),
            ],
        )

        # Pre-create an existing BOM file to test automatic backup on overwrite
        out_bom = m_dir / "BOM_110C1B3LV0.xlsm"
        out_bom.write_bytes(b"OLD_DUMMY_BOM")

        builder = FormSsbomTemplateBuilder()
        with FormSsbomBatchSession() as session:
            result = builder.build_for_machine(
                machine_code="110C1B3LV0",
                machine_dir=m_dir,
                plm_path=plm_path,
                r3_path=r3_path,
                overwrite=True,
                session=session,
            )

        assert result.exists()
        with zipfile.ZipFile(result, "r") as zf:
            assert "xl/vbaProject.bin" in zf.namelist()

        # Verify backup created & raw/member files archived
        capnhat_old = m_dir / "capnhat" / "old"
        backups = list(capnhat_old.glob("BOM_110C1B3LV0_backup_*.xlsm"))
        assert len(backups) == 1
        assert (capnhat_old / "PLM_110C1B3LV0.xlsx").exists()
        assert (capnhat_old / "R3_110C1B3LV0.xls").exists()
        assert (m_dir / "phutrach" / "Chinh_mecha1.1.xlsm").exists()
        assert not (m_dir / "Chinh_mecha1.1.xlsm").exists()

        wb = openpyxl.load_workbook(result, data_only=False, keep_vba=True)
        try:
            assert wb.sheetnames == ["Tongket", "List JIG", "MSI_7980_7990", "CTTT", "PLM", "R3", "CTTT_Total"]
            ws_cttt = wb["CTTT"]
            assert ws_cttt["C3"].value == "302K901010"
            assert ws_cttt["C4"].value == 30391099  # numeric part normalized to int!
            assert ws_cttt["F3"].value == "Chinh_mecha1.1"
            assert ws_cttt["Q3"].value == "OK explain"
            # Template formulas untouched
            assert str(ws_cttt["G3"].value).startswith("=VLOOKUP")
            assert str(ws_cttt["K3"].value).startswith("=VLOOKUP")
            assert str(ws_cttt["M3"].value).startswith("=VLOOKUP")
            assert str(ws_cttt["R3"].value).startswith("=IF")

            ws_plm = wb["PLM"]
            assert ws_plm["C2"].value == "302K901010"
            assert ws_plm["C3"].value == 30391099
            assert ws_plm["E2"].value == 2
            assert ws_plm["L2"].value == 2
            assert str(ws_plm["N3"].value).startswith("=VLOOKUP")

            ws_r3 = wb["R3"]
            assert ws_r3["E12"].value == "302K901010"
            assert ws_r3["G12"].value == 2 or str(ws_r3["G12"].value) == "02"
            assert float(ws_r3["J12"].value) == 2.0
            assert ws_r3["T11"].value == "PART CODE"
            assert str(ws_r3["T12"].value).startswith("=IF")

            ws_msi = wb["MSI_7980_7990"]
            assert ws_msi["A3"].value == "302K993050"
            assert ws_msi["C3"].value is not None  # Fixed UNIT name preserved!
            assert ws_msi["C49"].value == "302K934010"
            assert ws_msi["I49"].value == "302K934020"
            assert ws_msi["K49"].value == 3
        finally:
            wb.close()

    def test_virgo_revlev_in_col_f_alignment(self, tmp_path: Path) -> None:
        from src.reporting.form_ssbom_builder import parse_raw_r3_to_cs12_17cols

        r3_virgo = tmp_path / "R3_Virgo.xls"
        _create_sap_cs12_tsv_xls(
            r3_virgo,
            [(".1", "302FP01010", "03", 5.0)],
            virgo_revlev_col_f=True,
        )
        rows = parse_raw_r3_to_cs12_17cols(r3_virgo)
        assert len(rows) >= 12
        # Row 10 (idx 9): G (idx 6) == 'RevLev', J (idx 9) == 'Qty'
        assert rows[9][6] == "RevLev"
        # Row 12 (idx 11): E (idx 4) == '302FP01010', G (idx 6) == 3, J (idx 9) == 5
        assert rows[11][4] == "302FP01010"
        assert rows[11][6] == 3
        assert rows[11][9] == 5

    def test_real_excel_com_pivots_and_vlookup_evaluation(
        self, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        import os

        if os.environ.get("SSBOM_DISABLE_EXCEL_COM") == "1" and os.environ.get("SSBOM_FORCE_REAL_EXCEL_COM") != "1":
            pytest.skip("SSBOM_DISABLE_EXCEL_COM=1 set")
        monkeypatch.setenv("SSBOM_DISABLE_EXCEL_COM", "0")

        monkeypatch.setattr("src.reporting.form_ssbom_builder.is_unc_path_accessible", lambda *a, **k: False)
        m_dir = tmp_path / "T10C2B3NL1"
        m_dir.mkdir(parents=True)

        _create_member_workbook(
            m_dir / "Chinh_mecha1.1.xlsm",
            cttt_rows=[
                ("HONTAI", "01", "302K901010", "BRACKET A", 2.0, "OK note"),
                ("FUSER", "02", "30391099", "SCREW M3", 4.0, ""),
            ],
        )
        plm_path = m_dir / "PLM_T10C2B3NL1.xlsx"
        _create_tc14_plm_xlsx(
            plm_path,
            [
                (1, "302K901010", 2.0, "BRACKET A", "02"),
                (2, "30391099", 4.0, "SCREW M3", "01"),
            ],
        )
        r3_path = m_dir / "R3_T10C2B3NL1.xls"
        _create_sap_cs12_tsv_xls(
            r3_path,
            [
                (".1", "302K901010", "02", 2.0),
                ("..2", "30391099", "01", 4.0),
            ],
        )

        builder = FormSsbomTemplateBuilder()
        with FormSsbomBatchSession(use_excel_com=True) as session:
            if session.excel is None:
                pytest.skip("Excel COM not available on host")
            out_file = builder.build_for_machine(
                machine_code="T10C2B3NL1",
                machine_dir=m_dir,
                plm_path=plm_path,
                r3_path=r3_path,
                session=session,
            )

        wb_val = openpyxl.load_workbook(out_file, data_only=True)
        try:
            ws_cttt = wb_val["CTTT"]
            # Row 3 (302K901010) and Row 4 (30391099) must match PLM & R3 100% -> 'OK'!
            assert ws_cttt["G3"].value == 2
            assert ws_cttt["H3"].value == "OK"
            assert ws_cttt["K3"].value == 2
            assert ws_cttt["L3"].value == "OK"
            assert ws_cttt["N3"].value == "OK"
            assert ws_cttt["R3"].value == "OK"

            assert ws_cttt["G4"].value == 4
            assert ws_cttt["H4"].value == "OK"
            assert ws_cttt["K4"].value == 4
            assert ws_cttt["L4"].value == "OK"
            assert ws_cttt["N4"].value == "OK"
            assert ws_cttt["R4"].value == "OK"
        finally:
            wb_val.close()

    def test_inheritance_engine_plm_and_r3_updates_preserve_form_ssbom_layout(
        self, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        from src.core.inheritance_engine import (
            update_r3_in_workbook,
            update_workbook_with_inheritance,
        )

        monkeypatch.setenv("SSBOM_DISABLE_EXCEL_COM", "1")
        monkeypatch.setattr("src.reporting.form_ssbom_builder.is_unc_path_accessible", lambda *a, **k: False)

        m_dir = tmp_path / "110C1B3LV0"
        m_dir.mkdir(parents=True)
        _create_member_workbook(
            m_dir / "Chinh_mecha1.1.xlsm",
            cttt_rows=[("HONTAI", "01", "302K901010", "BRACKET A", 2.0, "")],
        )
        plm_v1 = m_dir / "PLM_v1.xlsx"
        _create_tc14_plm_xlsx(plm_v1, [(1, "302K901010", 2.0, "BRACKET A", "01")])
        r3_v1 = m_dir / "R3_v1.xls"
        _create_sap_cs12_tsv_xls(r3_v1, [(".1", "302K901010", "01", 2.0)])

        out_bom = FormSsbomTemplateBuilder().build_for_machine(
            machine_code="110C1B3LV0",
            machine_dir=m_dir,
            plm_path=plm_v1,
            r3_path=r3_v1,
        )

        # Add an engineer explanation in PLM!O2..Q2 before PLM v2 update
        wb_edit = openpyxl.load_workbook(out_bom, keep_vba=True)
        wb_edit["PLM"]["O2"] = "Giữ ghi chú PLM"
        wb_edit["PLM"]["P2"] = "Chinh_mecha1.1"
        wb_edit["PLM"]["Q2"] = "OK"
        wb_edit.save(out_bom)
        wb_edit.close()

        # Run PLM v2 update
        plm_v2 = m_dir / "PLM_v2.xlsx"
        _create_tc14_plm_xlsx(
            plm_v2,
            [
                (1, "302K901010", 3.0, "BRACKET A", "02"),
                (2, "30391099", 4.0, "SCREW M3", "01"),
            ],
        )
        sum_plm = update_workbook_with_inheritance(out_bom, plm_v2, source_raw_file=plm_v2)
        assert sum_plm.success is True
        assert sum_plm.archived_sheet_name == "PLM_old"

        # Run R3 v2 update (CS12 TSV .xls)
        r3_v2 = m_dir / "R3_v2.xls"
        _create_sap_cs12_tsv_xls(
            r3_v2,
            [
                (".1", "302K901010", "02", 3.0),
                ("..2", "30391099", "01", 4.0),
            ],
        )
        sum_r3 = update_r3_in_workbook(out_bom, r3_v2, source_raw_file=r3_v2)
        assert sum_r3.success is True
        assert sum_r3.archived_sheet_name == "R3_old"

        wb_after = openpyxl.load_workbook(out_bom, data_only=False, keep_vba=True)
        try:
            assert "PLM_old" in wb_after.sheetnames
            assert "R3_old" in wb_after.sheetnames

            ws_plm = wb_after["PLM"]
            assert ws_plm["O2"].value == "Giữ ghi chú PLM"
            assert ws_plm["C3"].value == 30391099
            # Col N reverse VLOOKUP formula MUST be preserved on form_ssbom workbooks!
            assert str(ws_plm["N2"].value).startswith("=VLOOKUP")
            assert str(ws_plm["N3"].value).startswith("=VLOOKUP")

            ws_r3 = wb_after["R3"]
            # CS12 layout (E12=Component, G12=RevLev, J12=Qty, T11='PART CODE', T12 formula) MUST be preserved!
            assert ws_r3["T11"].value == "PART CODE"
            assert str(ws_r3["T12"].value).startswith("=IF")
            assert ws_r3["E12"].value == "302K901010"
            assert ws_r3["E13"].value == 30391099
            assert float(ws_r3["J12"].value) == 3.0
        finally:
            wb_after.close()


