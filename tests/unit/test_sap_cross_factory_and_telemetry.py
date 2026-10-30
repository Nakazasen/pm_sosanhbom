"""Unit tests for cross-factory SAP R3 resilience (VN/CN/JP) and centralized error telemetry."""

from __future__ import annotations

import json
from pathlib import Path
from unittest.mock import MagicMock

from src.automation.sap.cs12 import CS12Service
from src.automation.sap.models import (
    CS12Params,
    SAPConnectionError,
    SAPCredentials,
)
from src.core.error_telemetry import build_diagnostic_report_text, upload_diagnostic_report
from src.core.path_utils import normalize_cross_factory_unc_path
from src.ui.i18n import sanitize_error_for_user


def test_normalize_cross_factory_unc_path() -> None:
    raw = r"\\fstvn01\Data\00_KDTVN Common(KDTVN共通)\⑤Production Engineering(製造技術)\Hang muc can luu\Vinh\Pm_sosanhBOM"
    norm = normalize_cross_factory_unc_path(raw)
    assert norm.startswith(r"\\fstvn01.kdtvn.local\Data\00_KDTVN Common")


def test_sap_credentials_from_settings_and_china_plant_auto_switch(tmp_path: Path) -> None:
    cfg = tmp_path / "settings.json"
    cfg.write_text(
        json.dumps(
            {
                "sap": {
                    "system_id": "P1J(ERP60-AWS)-VN",
                    "client": "100",
                    "username": "v130474",
                    "password": "0123456789",
                    "language": "EN",
                    "plant": "2200",
                }
            }
        ),
        encoding="utf-8",
    )

    # 1. Default VN plant
    creds_vn = SAPCredentials.from_settings(config_path=cfg, prefer_plant="2200")
    assert creds_vn.username == "v130474"
    assert creds_vn.system == "P1J(ERP60-AWS)-VN"

    # 2. China plant 2100 selected on uncustomized VN settings -> auto-switches to China account
    creds_cn = SAPCredentials.from_settings(config_path=cfg, prefer_plant="2100")
    assert creds_cn.username == "C03000789C"
    assert creds_cn.password == "kdtcn2026"
    assert creds_cn.system == "P1J(ERP60-AWS)-CN"


def test_sanitize_error_for_user_classifies_sap_connection_error_correctly() -> None:
    exc = SAPConnectionError("Failed to open connection to SAP system 'P1J(ERP60-AWS)-VN'")
    msg = sanitize_error_for_user(exc)
    assert "ERR_SAP_COM" in msg
    assert "ERR_NETWORK" not in msg
    assert "P1J(ERP60-AWS)-VN" in msg


def test_cs12_cross_plant_fallback_when_no_bom_in_initial_plant(tmp_path: Path) -> None:
    """Verify CS12Service detects 'E: ... no BOM is available' even when MessageType='S'
    and automatically retries alternate plant (2200 -> 2100).
    """
    session = MagicMock()
    fields: dict[str, MagicMock] = {}

    sbar = MagicMock()
    exec_calls = [0]

    def get_field(fid: str) -> MagicMock:
        if fid == "wnd[0]/sbar":
            return sbar
        if fid not in fields:
            m = MagicMock()
            m.Text = ""
            fields[fid] = m
        return fields[fid]

    def on_exec_press() -> None:
        exec_calls[0] += 1
        current_plant = fields["wnd[0]/usr/ctxtRC29L-WERKS"].Text
        if current_plant == "2200":
            # Simulate real SAP behavior: MessageType='S' with 'E: to ... no BOM is available'
            sbar.MessageType = "S"
            sbar.Text = "E: to 110C3M3CN0/2200/PP01 no BOM is available"
        else:
            sbar.MessageType = "S"
            sbar.Text = ""

    params = CS12Params(
        material="110C3M3CN0",
        plant="2200",
        destination_dir=tmp_path,
    )

    def on_save_press() -> None:
        out_file = tmp_path / params.expected_filename
        out_file.write_text("Level\tMaterial\n1\tPART1\n", encoding="utf-8")

    session.findById.side_effect = get_field
    get_field("wnd[0]/tbar[1]/btn[8]").press.side_effect = on_exec_press
    get_field("wnd[1]/tbar[0]/btn[0]").press.side_effect = on_save_press

    svc = CS12Service(session=session)
    res = svc.execute_cs12_and_export(params)
    assert res.success is True
    assert exec_calls[0] == 2
    assert fields["wnd[0]/usr/ctxtRC29L-WERKS"].Text == "2100"


def test_error_telemetry_report_generation_masks_passwords() -> None:
    inc_id, text = build_diagnostic_report_text(
        context_title="sap_r3_test",
        error_summary="SAP Error [E]: Material 1102R03NL0 not found",
        extra_logs=["Connecting to SAP...", "Failed on CS12"],
    )
    assert inc_id.startswith("LOG-")
    assert "SAP Error [E]: Material 1102R03NL0 not found" in text
    assert "Connecting to SAP..." in text
    assert "kdtcn2026" not in text
    assert "0123456789" not in text


def test_language_switch_zh_automatically_switches_sap_settings_and_dialog(tmp_path: Path, qapp) -> None:
    from src.gui.settings_dialog import DEFAULT_SETTINGS, SettingsDialog
    from src.ui.i18n import get_i18n, save_language_preference

    cfg_file = tmp_path / "settings.json"
    cfg_file.write_text(json.dumps(DEFAULT_SETTINGS), encoding="utf-8")

    try:
        # Switch to Chinese (zh) -> automatically updates settings.json SAP to China preset
        get_i18n().set_language("zh")
        save_language_preference("zh", config_path=cfg_file)

        saved = json.loads(cfg_file.read_text(encoding="utf-8"))
        assert saved["sap"]["system_id"] == "P1J(ERP60-AWS)-CN"
        assert saved["sap"]["username"] == "C03000789C"
        assert saved["sap"]["password"] == "kdtcn2026"
        assert saved["sap"]["plant"] == "2100"

        # Opening SettingsDialog in Chinese shows China SAP R3 configuration automatically
        dlg = SettingsDialog(config_path=cfg_file)
        assert dlg.sap_system_edit.text() == "P1J(ERP60-AWS)-CN"
        assert dlg.sap_user_edit.text() == "C03000789C"
        assert dlg.sap_plant_edit.text() == "2100"
        assert dlg.sap_preset_combo.currentData() == "CN"

        # Switching back to Vietnamese (vi) switches back to Vietnam SAP R3 preset
        get_i18n().set_language("vi")
        save_language_preference("vi", config_path=cfg_file)
        assert dlg.sap_system_edit.text() == "P1J(ERP60-AWS)-VN"
        assert dlg.sap_user_edit.text() == "v130474"
        assert dlg.sap_plant_edit.text() == "2200"
        assert dlg.sap_preset_combo.currentData() == "VN"
    finally:
        get_i18n().set_language("vi")
