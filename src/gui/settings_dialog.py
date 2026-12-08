"""Settings and Configuration Dialog for SSBOM Application.

Allows configuration and validation of:
- Siemens Teamcenter TC14 Web Active Workspace credentials, URL, browser type, and timeouts.
- SAP R3 CS12 transaction logon parameters, plant, usage, and saplogon.exe paths.
- Project directories, master Fix Serial file path, and report output paths.
- UI Theme & Language (Light / Dark / System + Tiếng Việt / 日本語 / 中文) with live preview.
"""

from __future__ import annotations

import json
import logging
import os
from pathlib import Path
import threading
from typing import Any

from PyQt6.QtCore import pyqtSignal
from PyQt6.QtWidgets import (
    QCheckBox,
    QComboBox,
    QDialog,
    QFileDialog,
    QFormLayout,
    QGroupBox,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QMessageBox,
    QPushButton,
    QSpinBox,
    QTabWidget,
    QVBoxLayout,
    QWidget,
)

from src.core.path_utils import (
    get_app_base_dir,
    get_canonical_default_workspace_dir,
    get_default_settings_path,
    is_incomplete_unc_path,
    is_protected_repo_settings_path,
    is_unc_path,
    normalize_cross_factory_unc_path,
    safe_dialog_start_dir,
    safe_exists,
)
from src.gui.styles import (
    apply_smart_dialog_geometry,
    ensure_window_fits_screen,
    get_theme_manager,
)
from src.ui.i18n import (
    SUPPORTED_LANGUAGES,
    get_i18n,
    sanitize_error_for_user,
    save_language_preference,
    t,
)

logger = logging.getLogger(__name__)

DEFAULT_CONFIG_PATH = Path("config/settings.json")
FALLBACK_CONFIG_PATH = Path.home() / ".ssbom" / "config.json"

DEFAULT_DICT_PATH = (
    r"\\fstvn01.kdtvn.local\Data\00_KDTVN Common(KDTVN共通)\⑤Production Engineering(製造技術)"
    r"\Hang muc can luu\Vinh\Pm_sosanhBOM\file_loaimay_nhommail.xlsx"
)
DEFAULT_MEMBER_TEMPLATE = (
    r"\\fstvn01.kdtvn.local\Data\00_KDTVN Common(KDTVN共通)\⑤Production Engineering(製造技術)"
    r"\Hang muc can luu\Vinh\Pm_sosanhBOM\formnguoidung.xlsm"
)
DEFAULT_MASTER_TEMPLATE = (
    r"\\fstvn01.kdtvn.local\Data\00_KDTVN Common(KDTVN共通)\⑤Production Engineering(製造技術)"
    r"\Hang muc can luu\Vinh\Pm_sosanhBOM\tonghop_new12052026_ma1.xlsm"
)

_default_base = get_app_base_dir()
_default_workspace_base = get_canonical_default_workspace_dir()
DEFAULT_SETTINGS: dict[str, Any] = {
    "tc14": {
        "base_url": "http://tcmp3gwb:3000/",
        "username": "vn_pe02",
        "password": "vn_pe02",
        "browser": "edge",
        "headless": True,
        "timeout": 30,
    },
    "sap": {
        "system_id": "P1J(ERP60-AWS)-VN",
        "client": "100",
        "username": "v130474",
        "password": "0123456789",
        "language": "EN",
        "plant": "2200",
        "bom_usage": "pp01",
        "alternative": "01",
        "saplogon_path": r"C:\Program Files (x86)\SAP\FrontEnd\SAPgui\saplogon.exe",
    },
    "paths": {
        "base_dir": str(_default_workspace_base),
        "fix_serial_path": str(_default_base / "FIX_SERIAL_DLTOOL_VER010.xls"),
        "reports_dir": str(_default_base / "Reports"),
        "default_model": "Virgo",
        "shared_db_path": r"\\fstvn01.kdtvn.local\Data\00_KDTVN Common(KDTVN共通)\⑤Production Engineering(製造技術)\Hang muc can luu\Vinh\Pm_sosanhBOM\ssbom_master.db",
        "update_dir": r"\\fstvn01.kdtvn.local\Data\00_KDTVN Common(KDTVN共通)\⑤Production Engineering(製造技術)\Hang muc can luu\Vinh\Pm_sosanhBOM\release_update",
    },
    "email": {
        "test_mode": True,
        "test_recipient": "vinh.bd@dtvn.kyocera.com",
        "default_sender": "vn_pe03@dtvn.kyocera.com",
    },
    "templates": {
        "dict_path": DEFAULT_DICT_PATH,
        "member_template": DEFAULT_MEMBER_TEMPLATE,
        "master_template": DEFAULT_MASTER_TEMPLATE,
    },
    "ui": {
        "theme": "light",
        "language": "vi",
    },
}


class SettingsDialog(QDialog):
    """Modal dialog for modifying and testing application settings."""

    settings_saved = pyqtSignal(dict)

    def __init__(
        self,
        parent: QWidget | None = None,
        config_path: Path | None = None,
    ) -> None:
        super().__init__(parent)
        self.setWindowTitle(t("settings.title"))

        self.config_path = get_default_settings_path(config_path=config_path)

        self._current_settings: dict[str, Any] = json.loads(json.dumps(DEFAULT_SETTINGS))
        self._init_ui()
        self._is_compact = apply_smart_dialog_geometry(
            self,
            ideal_w=580,
            ideal_h=480,
            min_w=460,
            min_h=340,
            max_w_ratio=0.92,
            max_h_ratio=0.86,
            margin_bottom=20,
        )
        self.load_from_file()
        get_i18n().subscribe(self.retranslate_ui)

    def showEvent(self, event: Any) -> None:
        super().showEvent(event)
        ensure_window_fits_screen(self, margin_bottom=20)

    def _unsubscribe_i18n(self) -> None:
        try:
            get_i18n().unsubscribe(self.retranslate_ui)
        except Exception:
            pass

    def done(self, result: int) -> None:
        self._unsubscribe_i18n()
        super().done(result)

    def closeEvent(self, event: Any) -> None:
        self._unsubscribe_i18n()
        super().closeEvent(event)

    def _init_ui(self) -> None:
        """Create tabbed configuration interface."""
        theme_mgr = get_theme_manager()
        self.setWindowIcon(theme_mgr.get_styled_icon("settings"))

        main_layout = QVBoxLayout(self)

        self.tab_widget = QTabWidget()
        main_layout.addWidget(self.tab_widget)

        # Tab 1: Teamcenter TC24
        tc_widget = QWidget()
        tc_layout = QVBoxLayout(tc_widget)
        self.grp_tc_conn = QGroupBox(t("settings.tc14.group_conn"))
        tc_form = QFormLayout(self.grp_tc_conn)

        self.tc_url_edit = QLineEdit()
        self.tc_user_edit = QLineEdit()
        self.tc_pass_edit = QLineEdit()
        self.tc_pass_edit.setEchoMode(QLineEdit.EchoMode.Password)

        self.tc_browser_combo = QComboBox()
        self.tc_browser_combo.addItems(["edge", "chrome"])

        self.tc_headless_check = QCheckBox(t("settings.tc14.headless_chk"))
        self.tc_headless_check.setChecked(True)
        self.tc_headless_chk = self.tc_headless_check

        self.tc_timeout_spin = QSpinBox()
        self.tc_timeout_spin.setRange(5, 120)
        self.tc_timeout_spin.setValue(30)
        self.tc_timeout_spin.setSuffix(t("settings.tc14.timeout_suffix"))

        self.lbl_tc_url = QLabel(t("settings.tc14.base_url"))
        self.lbl_tc_user = QLabel(t("settings.tc14.username"))
        self.lbl_tc_pass = QLabel(t("settings.tc14.password"))
        self.lbl_tc_browser = QLabel(t("settings.tc14.browser"))
        self.lbl_tc_headless = QLabel(t("settings.tc14.run_mode"))
        self.lbl_tc_timeout = QLabel(t("settings.tc14.timeout_ms"))

        tc_form.addRow(self.lbl_tc_url, self.tc_url_edit)
        tc_form.addRow(self.lbl_tc_user, self.tc_user_edit)
        tc_form.addRow(self.lbl_tc_pass, self.tc_pass_edit)
        tc_form.addRow(self.lbl_tc_browser, self.tc_browser_combo)
        tc_form.addRow(self.lbl_tc_headless, self.tc_headless_check)
        tc_form.addRow(self.lbl_tc_timeout, self.tc_timeout_spin)

        tc_btn_layout = QHBoxLayout()
        self.btn_test_tc = QPushButton(t("settings.tc14.btn_test"))
        self.btn_test_tc.setIcon(theme_mgr.get_styled_icon("refresh"))
        self.btn_test_tc.clicked.connect(self._test_tc_connection)
        tc_btn_layout.addWidget(self.btn_test_tc)
        tc_btn_layout.addStretch()

        tc_layout.addWidget(self.grp_tc_conn)
        tc_layout.addLayout(tc_btn_layout)
        tc_layout.addStretch()
        self.tab_widget.addTab(tc_widget, theme_mgr.get_styled_icon("layers"), t("settings.tab.tc14"))

        # Tab 2: SAP R3
        sap_widget = QWidget()
        sap_layout = QVBoxLayout(sap_widget)
        self.grp_sap_conn = QGroupBox(t("settings.sap.group_conn"))
        sap_form = QFormLayout(self.grp_sap_conn)

        self.sap_preset_combo = QComboBox()
        self.sap_preset_combo.addItem(t("settings.sap.preset_vn"), "VN")
        self.sap_preset_combo.addItem(t("settings.sap.preset_cn"), "CN")
        self.sap_preset_combo.currentIndexChanged.connect(self._on_sap_preset_changed)

        self.sap_system_edit = QLineEdit()
        self.sap_client_edit = QLineEdit()
        self.sap_user_edit = QLineEdit()
        self.sap_pass_edit = QLineEdit()
        self.sap_pass_edit.setEchoMode(QLineEdit.EchoMode.Password)
        self.sap_pass_edit.setPlaceholderText(t("settings.sap.password_placeholder"))
        self.sap_lang_edit = QLineEdit()
        self.sap_plant_edit = QLineEdit()
        self.sap_usage_edit = QLineEdit()
        self.sap_alt_edit = QLineEdit()

        sap_path_layout = QHBoxLayout()
        self.sap_path_edit = QLineEdit()
        self.btn_browse_sap = QPushButton(t("common.browse"))
        self.btn_browse_sap.setIcon(theme_mgr.get_styled_icon("folder"))
        self.btn_browse_sap.clicked.connect(self._browse_saplogon)
        sap_path_layout.addWidget(self.sap_path_edit)
        sap_path_layout.addWidget(self.btn_browse_sap)

        self.lbl_sap_preset = QLabel(t("settings.sap.preset_label"))
        self.lbl_sap_sys = QLabel(t("settings.sap.system_id"))
        self.lbl_sap_client = QLabel(t("settings.sap.client"))
        self.lbl_sap_user = QLabel(t("settings.sap.username"))
        self.lbl_sap_pass = QLabel(t("settings.sap.password"))
        self.lbl_sap_lang = QLabel(t("settings.sap.language"))
        self.lbl_sap_plant = QLabel(t("settings.sap.plant"))
        self.lbl_sap_usage = QLabel(t("settings.sap.bom_usage"))
        self.lbl_sap_alt = QLabel(t("settings.sap.alternative"))
        self.lbl_sap_path = QLabel(t("settings.sap.saplogon_path"))

        sap_form.addRow(self.lbl_sap_preset, self.sap_preset_combo)
        sap_form.addRow(self.lbl_sap_sys, self.sap_system_edit)
        sap_form.addRow(self.lbl_sap_client, self.sap_client_edit)
        sap_form.addRow(self.lbl_sap_user, self.sap_user_edit)
        sap_form.addRow(self.lbl_sap_pass, self.sap_pass_edit)
        sap_form.addRow(self.lbl_sap_lang, self.sap_lang_edit)
        sap_form.addRow(self.lbl_sap_plant, self.sap_plant_edit)
        sap_form.addRow(self.lbl_sap_usage, self.sap_usage_edit)
        sap_form.addRow(self.lbl_sap_alt, self.sap_alt_edit)
        sap_form.addRow(self.lbl_sap_path, sap_path_layout)

        sap_btn_layout = QHBoxLayout()
        self.btn_test_sap = QPushButton(t("settings.sap.btn_test"))
        self.btn_test_sap.setIcon(theme_mgr.get_styled_icon("refresh"))
        self.btn_test_sap.clicked.connect(self._test_sap_connection)
        sap_btn_layout.addWidget(self.btn_test_sap)
        sap_btn_layout.addStretch()

        sap_layout.addWidget(self.grp_sap_conn)
        sap_layout.addLayout(sap_btn_layout)
        sap_layout.addStretch()
        self.tab_widget.addTab(sap_widget, theme_mgr.get_styled_icon("download"), t("settings.tab.sap"))

        # Tab 3: Directories and Paths
        path_widget = QWidget()
        path_layout = QVBoxLayout(path_widget)
        self.grp_paths = QGroupBox(t("settings.paths.group_dirs"))
        path_form = QFormLayout(self.grp_paths)

        # Base Dir
        base_layout = QHBoxLayout()
        self.base_dir_edit = QLineEdit()
        self.btn_browse_base = QPushButton(t("common.browse"))
        self.btn_browse_base.setIcon(theme_mgr.get_styled_icon("folder"))
        self.btn_browse_base.clicked.connect(
            lambda: self._browse_dir(self.base_dir_edit, t("settings.paths.browse_base_title"))
        )
        base_layout.addWidget(self.base_dir_edit)
        base_layout.addWidget(self.btn_browse_base)

        # Fix serial path
        fs_layout = QHBoxLayout()
        self.fs_path_edit = QLineEdit()
        self.btn_browse_fs = QPushButton(t("common.browse"))
        self.btn_browse_fs.setIcon(theme_mgr.get_styled_icon("folder"))
        self.btn_browse_fs.clicked.connect(self._browse_fix_serial)
        fs_layout.addWidget(self.fs_path_edit)
        fs_layout.addWidget(self.btn_browse_fs)

        # Reports dir
        rep_layout = QHBoxLayout()
        self.reports_dir_edit = QLineEdit()
        self.btn_browse_rep = QPushButton(t("common.browse"))
        self.btn_browse_rep.setIcon(theme_mgr.get_styled_icon("folder"))
        self.btn_browse_rep.clicked.connect(
            lambda: self._browse_dir(self.reports_dir_edit, t("settings.paths.browse_rep_title"))
        )
        rep_layout.addWidget(self.reports_dir_edit)
        rep_layout.addWidget(self.btn_browse_rep)

        # Shared Database path (SQLite LAN)
        shared_db_layout = QHBoxLayout()
        self.shared_db_edit = QLineEdit()
        self.btn_browse_db = QPushButton(t("common.browse"))
        self.btn_browse_db.setIcon(theme_mgr.get_styled_icon("folder"))
        self.btn_browse_db.clicked.connect(self._browse_shared_db)
        shared_db_layout.addWidget(self.shared_db_edit)
        shared_db_layout.addWidget(self.btn_browse_db)

        # Update LAN Directory (.ssbupdate)
        update_dir_layout = QHBoxLayout()
        self.update_dir_edit = QLineEdit()
        self.btn_browse_update = QPushButton(t("common.browse"))
        self.btn_browse_update.setIcon(theme_mgr.get_styled_icon("folder"))
        self.btn_browse_update.clicked.connect(
            lambda: self._browse_dir(self.update_dir_edit, t("settings.paths.browse_update_title"))
        )
        update_dir_layout.addWidget(self.update_dir_edit)
        update_dir_layout.addWidget(self.btn_browse_update)

        self.default_model_combo = QComboBox()
        self.default_model_combo.addItems(["Virgo", "Libra2", "Iris2024", "Sirius2", "Mebius", "Polaris"])

        self.lbl_base_dir = QLabel(t("settings.paths.workspace_base_dir"))
        self.lbl_fs_path = QLabel(t("settings.paths.fix_serial_path"))
        self.lbl_rep_dir = QLabel(t("settings.paths.reports_output_dir"))
        self.lbl_shared_db = QLabel(t("settings.paths.shared_db_path"))
        self.lbl_update_dir = QLabel(t("settings.paths.update_dir"))

        path_form.addRow(self.lbl_base_dir, base_layout)
        path_form.addRow(self.lbl_fs_path, fs_layout)
        path_form.addRow(self.lbl_rep_dir, rep_layout)
        path_form.addRow(self.lbl_shared_db, shared_db_layout)
        path_form.addRow(self.lbl_update_dir, update_dir_layout)

        path_layout.addWidget(self.grp_paths)
        path_layout.addStretch()
        self.tab_widget.addTab(path_widget, theme_mgr.get_styled_icon("folder"), t("settings.tab.paths"))

        # Tab 4: Giao diện (UI Theme & Language)
        theme_widget = QWidget()
        theme_layout = QVBoxLayout(theme_widget)
        self.grp_theme = QGroupBox(t("settings.ui.group_title"))
        theme_form = QFormLayout(self.grp_theme)

        self.theme_combo = QComboBox()
        self.theme_combo.addItem(t("settings.ui.theme_light"), "light")
        self.theme_combo.addItem(t("settings.ui.theme_dark"), "dark")
        self.theme_combo.addItem(t("settings.ui.theme_system"), "system")
        self.theme_combo.currentIndexChanged.connect(self._on_theme_selection_changed)

        self.lbl_theme_mode = QLabel(t("settings.ui.theme_mode"))
        theme_form.addRow(self.lbl_theme_mode, self.theme_combo)

        self.lbl_language = QLabel(t("settings.ui.language_label"))
        self.language_combo = QComboBox()
        for code, name in SUPPORTED_LANGUAGES.items():
            self.language_combo.addItem(f"{name} ({code.upper()})", code)
        idx_cur_lang = self.language_combo.findData(get_i18n().current_language)
        if idx_cur_lang >= 0:
            self.language_combo.setCurrentIndex(idx_cur_lang)
        self.language_combo.currentIndexChanged.connect(self._on_language_selection_changed)
        theme_form.addRow(self.lbl_language, self.language_combo)

        self.lbl_theme_desc = QLabel(t("settings.ui.theme_desc"))
        self.lbl_theme_desc.setWordWrap(True)
        desc_fg = "#94A3B8" if theme_mgr.is_dark() else "#475569"
        self.lbl_theme_desc.setStyleSheet(f"color: {desc_fg}; font-size: 11.5px; line-height: 1.4; padding-top: 8px;")
        theme_layout.addWidget(self.grp_theme)
        theme_layout.addWidget(self.lbl_theme_desc)
        theme_layout.addStretch()
        self.tab_widget.addTab(theme_widget, theme_mgr.get_styled_icon("sun"), t("settings.tab.ui_theme"))

        # Tab 5: Email & Mẫu Form Chuẩn
        mail_widget = QWidget()
        mail_layout = QVBoxLayout(mail_widget)

        self.grp_email = QGroupBox(t("settings.email.group_title"))
        email_form = QFormLayout(self.grp_email)

        self.email_test_mode_chk = QCheckBox(t("settings.email.test_mode_chk"))
        self.email_test_mode_chk.setChecked(True)

        self.email_test_recipient_edit = QLineEdit("vinh.bd@dtvn.kyocera.com")
        self.email_sender_edit = QLineEdit("vn_pe03@dtvn.kyocera.com")

        self.lbl_email_test_mode = QLabel(t("settings.email.mode_label"))
        self.lbl_email_test_rcpt = QLabel(t("settings.email.recipients_to"))
        self.lbl_email_sender = QLabel(t("settings.email.recipients_cc"))

        email_form.addRow(self.lbl_email_test_mode, self.email_test_mode_chk)
        email_form.addRow(self.lbl_email_test_rcpt, self.email_test_recipient_edit)
        email_form.addRow(self.lbl_email_sender, self.email_sender_edit)
        mail_layout.addWidget(self.grp_email)

        self.grp_templates = QGroupBox(t("settings.templates.group_title"))
        tmpl_form = QFormLayout(self.grp_templates)

        self.dict_path_edit = QLineEdit(DEFAULT_DICT_PATH)
        self.member_tmpl_edit = QLineEdit(DEFAULT_MEMBER_TEMPLATE)
        self.master_tmpl_edit = QLineEdit(DEFAULT_MASTER_TEMPLATE)

        self.lbl_dict_path = QLabel(t("settings.templates.dict_path"))
        self.lbl_member_tmpl = QLabel(t("settings.templates.member_template"))
        self.lbl_master_tmpl = QLabel(t("settings.templates.master_template"))

        tmpl_form.addRow(self.lbl_dict_path, self.dict_path_edit)
        tmpl_form.addRow(self.lbl_member_tmpl, self.member_tmpl_edit)
        tmpl_form.addRow(self.lbl_master_tmpl, self.master_tmpl_edit)
        mail_layout.addWidget(self.grp_templates)

        mail_layout.addStretch()
        self.tab_widget.addTab(mail_widget, theme_mgr.get_styled_icon("mail"), t("settings.tab.email"))

        # Dialog Buttons
        bottom_layout = QHBoxLayout()
        self.btn_reset = QPushButton(t("settings.btn_reset"))
        self.btn_reset.setIcon(theme_mgr.get_styled_icon("rotate-ccw"))
        self.btn_reset.clicked.connect(self.reset_to_defaults)

        self.btn_save = QPushButton(t("settings.btn_save"))
        self.btn_save.setIcon(theme_mgr.get_styled_icon("save", color="#FFFFFF"))
        self.btn_save.setDefault(True)
        self.btn_save.setStyleSheet("background-color: #059669; color: white; font-weight: bold; padding: 6px 14px;")
        self.btn_save.clicked.connect(self.save_and_close)

        self.btn_cancel = QPushButton(t("common.close"))
        self.btn_cancel.clicked.connect(self.reject)

        bottom_layout.addWidget(self.btn_reset)
        bottom_layout.addStretch()
        bottom_layout.addWidget(self.btn_save)
        bottom_layout.addWidget(self.btn_cancel)

        main_layout.addLayout(bottom_layout)

    def retranslate_ui(self, *_args: object) -> None:
        """Dynamically update all labels, tabs, buttons, and placeholders when language changes."""
        self.setWindowTitle(t("settings.title"))

        self.tab_widget.setTabText(0, t("settings.tab.tc14"))
        self.tab_widget.setTabText(1, t("settings.tab.sap"))
        self.tab_widget.setTabText(2, t("settings.tab.paths"))
        self.tab_widget.setTabText(3, t("settings.tab.ui_theme"))
        self.tab_widget.setTabText(4, t("settings.tab.email"))

        # Tab 1: TC14
        self.grp_tc_conn.setTitle(t("settings.tc14.group_conn"))
        self.lbl_tc_url.setText(t("settings.tc14.base_url"))
        self.lbl_tc_user.setText(t("settings.tc14.username"))
        self.lbl_tc_pass.setText(t("settings.tc14.password"))
        self.lbl_tc_browser.setText(t("settings.tc14.browser"))
        self.lbl_tc_headless.setText(t("settings.tc14.run_mode"))
        self.tc_headless_check.setText(t("settings.tc14.headless_chk"))
        self.lbl_tc_timeout.setText(t("settings.tc14.timeout_ms"))
        self.tc_timeout_spin.setSuffix(t("settings.tc14.timeout_suffix"))
        self.btn_test_tc.setText(t("settings.tc14.btn_test"))

        # Tab 2: SAP
        self.grp_sap_conn.setTitle(t("settings.sap.group_conn"))
        if hasattr(self, "lbl_sap_preset"):
            self.lbl_sap_preset.setText(t("settings.sap.preset_label"))
        if hasattr(self, "sap_preset_combo"):
            self.sap_preset_combo.blockSignals(True)
            self.sap_preset_combo.setItemText(0, t("settings.sap.preset_vn"))
            self.sap_preset_combo.setItemText(1, t("settings.sap.preset_cn"))
            self.sap_preset_combo.blockSignals(False)
        self.lbl_sap_sys.setText(t("settings.sap.system_id"))
        self.lbl_sap_client.setText(t("settings.sap.client"))
        self.lbl_sap_user.setText(t("settings.sap.username"))
        self.lbl_sap_pass.setText(t("settings.sap.password"))
        self.sap_pass_edit.setPlaceholderText(t("settings.sap.password_placeholder"))
        self.lbl_sap_lang.setText(t("settings.sap.language"))
        self.lbl_sap_plant.setText(t("settings.sap.plant"))
        self.lbl_sap_usage.setText(t("settings.sap.bom_usage"))
        self.lbl_sap_alt.setText(t("settings.sap.alternative"))
        self.lbl_sap_path.setText(t("settings.sap.saplogon_path"))
        self.btn_browse_sap.setText(t("common.browse"))
        self.btn_test_sap.setText(t("settings.sap.btn_test"))
        self._auto_sync_sap_preset_with_language()

        # Tab 3: Paths
        self.grp_paths.setTitle(t("settings.paths.group_dirs"))
        self.lbl_base_dir.setText(t("settings.paths.workspace_base_dir"))
        self.lbl_fs_path.setText(t("settings.paths.fix_serial_path"))
        self.lbl_rep_dir.setText(t("settings.paths.reports_output_dir"))
        self.lbl_shared_db.setText(t("settings.paths.shared_db_path"))
        self.lbl_update_dir.setText(t("settings.paths.update_dir"))
        self.btn_browse_base.setText(t("common.browse"))
        self.btn_browse_fs.setText(t("common.browse"))
        self.btn_browse_rep.setText(t("common.browse"))
        self.btn_browse_db.setText(t("common.browse"))
        self.btn_browse_update.setText(t("common.browse"))

        # Tab 4: UI Theme & Language
        self.grp_theme.setTitle(t("settings.ui.group_title"))
        self.lbl_theme_mode.setText(t("settings.ui.theme_mode"))
        self.theme_combo.blockSignals(True)
        self.theme_combo.setItemText(0, t("settings.ui.theme_light"))
        self.theme_combo.setItemText(1, t("settings.ui.theme_dark"))
        self.theme_combo.setItemText(2, t("settings.ui.theme_system"))
        self.theme_combo.blockSignals(False)

        self.lbl_language.setText(t("settings.ui.language_label"))
        idx_lang = self.language_combo.findData(get_i18n().current_language)
        if idx_lang >= 0 and self.language_combo.currentIndex() != idx_lang:
            self.language_combo.blockSignals(True)
            self.language_combo.setCurrentIndex(idx_lang)
            self.language_combo.blockSignals(False)

        self.lbl_theme_desc.setText(t("settings.ui.theme_desc"))

        # Tab 5: Email & Templates
        self.grp_email.setTitle(t("settings.email.group_title"))
        self.lbl_email_test_mode.setText(t("settings.email.mode_label"))
        self.email_test_mode_chk.setText(t("settings.email.test_mode_chk"))
        self.lbl_email_test_rcpt.setText(t("settings.email.recipients_to"))
        self.lbl_email_sender.setText(t("settings.email.recipients_cc"))

        self.grp_templates.setTitle(t("settings.templates.group_title"))
        self.lbl_dict_path.setText(t("settings.templates.dict_path"))
        self.lbl_member_tmpl.setText(t("settings.templates.member_template"))
        self.lbl_master_tmpl.setText(t("settings.templates.master_template"))

        # Footer Buttons
        self.btn_reset.setText(t("settings.btn_reset"))
        self.btn_save.setText(t("settings.btn_save"))
        self.btn_cancel.setText(t("common.close"))

    # =========================================================================
    # Data Loading & Persistence
    # =========================================================================

    def load_settings(self, settings_dict: dict[str, Any]) -> None:
        """Bind settings dictionary values into form input fields."""
        tc = settings_dict.get("tc14", {})
        self.tc_url_edit.setText(tc.get("base_url", DEFAULT_SETTINGS["tc14"]["base_url"]))
        self.tc_user_edit.setText(tc.get("username", DEFAULT_SETTINGS["tc14"]["username"]))
        self.tc_pass_edit.setText(tc.get("password", DEFAULT_SETTINGS["tc14"]["password"]))
        self.tc_browser_combo.setCurrentText(tc.get("browser", "edge"))
        self.tc_headless_check.setChecked(bool(tc.get("headless", True)))
        self.tc_timeout_spin.setValue(int(tc.get("timeout", 30)))

        sap = settings_dict.get("sap", {})
        self.sap_system_edit.setText(sap.get("system_id", DEFAULT_SETTINGS["sap"]["system_id"]))
        self.sap_client_edit.setText(sap.get("client", DEFAULT_SETTINGS["sap"]["client"]))
        self.sap_user_edit.setText(sap.get("username", DEFAULT_SETTINGS["sap"]["username"]))
        self.sap_pass_edit.setText(sap.get("password", DEFAULT_SETTINGS["sap"]["password"]))
        self.sap_lang_edit.setText(sap.get("language", DEFAULT_SETTINGS["sap"]["language"]))
        self.sap_plant_edit.setText(sap.get("plant", DEFAULT_SETTINGS["sap"]["plant"]))
        self.sap_usage_edit.setText(sap.get("bom_usage", DEFAULT_SETTINGS["sap"]["bom_usage"]))
        self.sap_alt_edit.setText(sap.get("alternative", DEFAULT_SETTINGS["sap"]["alternative"]))
        self.sap_path_edit.setText(sap.get("saplogon_path", DEFAULT_SETTINGS["sap"]["saplogon_path"]))
        self._sync_sap_preset_combo_from_fields()

        paths = settings_dict.get("paths", {})
        raw_base = str(paths.get("base_dir") or "").strip().strip('"').strip("'")
        if raw_base and not is_incomplete_unc_path(raw_base):
            disp_base = normalize_cross_factory_unc_path(raw_base) if is_unc_path(raw_base) else raw_base
        else:
            disp_base = DEFAULT_SETTINGS["paths"]["base_dir"]
        self.base_dir_edit.setText(disp_base)
        self.fs_path_edit.setText(paths.get("fix_serial_path", DEFAULT_SETTINGS["paths"]["fix_serial_path"]))
        self.reports_dir_edit.setText(paths.get("reports_dir", DEFAULT_SETTINGS["paths"]["reports_dir"]))
        self.shared_db_edit.setText(paths.get("shared_db_path", DEFAULT_SETTINGS["paths"]["shared_db_path"]))
        self.update_dir_edit.setText(paths.get("update_dir", DEFAULT_SETTINGS["paths"]["update_dir"]))
        model = paths.get("default_model", "Virgo")
        idx = self.default_model_combo.findText(model)
        if idx >= 0:
            self.default_model_combo.setCurrentIndex(idx)

        email_cfg = settings_dict.get("email", {})
        self.email_test_mode_chk.setChecked(bool(email_cfg.get("test_mode", DEFAULT_SETTINGS["email"]["test_mode"])))
        self.email_test_recipient_edit.setText(
            email_cfg.get("test_recipient", DEFAULT_SETTINGS["email"]["test_recipient"])
        )
        self.email_sender_edit.setText(email_cfg.get("default_sender", DEFAULT_SETTINGS["email"]["default_sender"]))

        tmpl_cfg = settings_dict.get("templates", {})
        self.dict_path_edit.setText(tmpl_cfg.get("dict_path", DEFAULT_SETTINGS["templates"]["dict_path"]))
        self.member_tmpl_edit.setText(
            tmpl_cfg.get("member_template", DEFAULT_SETTINGS["templates"]["member_template"])
        )
        self.master_tmpl_edit.setText(
            tmpl_cfg.get("master_template", DEFAULT_SETTINGS["templates"]["master_template"])
        )

        ui_cfg = settings_dict.get("ui", {})
        theme_code = ui_cfg.get("theme", settings_dict.get("theme", "light"))
        idx_t = self.theme_combo.findData(theme_code)
        if idx_t >= 0:
            self.theme_combo.setCurrentIndex(idx_t)

        lang_code = ui_cfg.get("language", settings_dict.get("language", get_i18n().current_language))
        idx_l = self.language_combo.findData(lang_code)
        if idx_l >= 0:
            self.language_combo.blockSignals(True)
            self.language_combo.setCurrentIndex(idx_l)
            self.language_combo.blockSignals(False)

        self._current_settings = json.loads(json.dumps(settings_dict)) if isinstance(settings_dict, dict) else {}

    def _on_sap_preset_changed(self, index: int) -> None:
        """Apply built-in factory SAP R3 preset (VN: 2200/v130474 or CN: 2100/C03000789C)."""
        presets = {
            "CN": {
                "system_id": "P1J(ERP60-AWS)-CN",
                "client": "100",
                "username": "C03000789C",
                "password": "kdtcn2026",
                "language": "EN",
                "plant": "2100",
                "bom_usage": "pp01",
                "alternative": "01",
            },
            "VN": dict(DEFAULT_SETTINGS["sap"]),
        }
        preset_code = str(self.sap_preset_combo.itemData(index) or "")
        preset = presets.get(preset_code)
        if preset:
            self.sap_system_edit.setText(preset["system_id"])
            self.sap_client_edit.setText(preset["client"])
            self.sap_user_edit.setText(preset["username"])
            self.sap_pass_edit.setText(preset["password"])
            self.sap_lang_edit.setText(preset["language"])
            self.sap_plant_edit.setText(preset["plant"])
            self.sap_usage_edit.setText(preset["bom_usage"])
            self.sap_alt_edit.setText(preset["alternative"])

    def _sync_sap_preset_combo_from_fields(self) -> None:
        """Update preset dropdown selection to reflect current SAP form fields without triggering overwrite."""
        if not hasattr(self, "sap_preset_combo"):
            return
        user_lower = self.sap_user_edit.text().strip().lower()
        plant_str = self.sap_plant_edit.text().strip()
        target_code = "CN" if (user_lower == "c03000789c" or plant_str == "2100") else "VN"
        idx = self.sap_preset_combo.findData(target_code)
        if idx >= 0 and self.sap_preset_combo.currentIndex() != idx:
            self.sap_preset_combo.blockSignals(True)
            self.sap_preset_combo.setCurrentIndex(idx)
            self.sap_preset_combo.blockSignals(False)

    def _auto_sync_sap_preset_with_language(self) -> None:
        """Automatically switch between default VN and CN SAP profiles when UI language is zh or vi."""
        lang = get_i18n().current_language
        user_lower = self.sap_user_edit.text().strip().lower()
        if lang == "zh" and user_lower in ("", "v130474"):
            self._on_sap_preset_changed(1)
            self._sync_sap_preset_combo_from_fields()
        elif lang == "vi" and user_lower in ("", "c03000789c"):
            self._on_sap_preset_changed(0)
            self._sync_sap_preset_combo_from_fields()

    def _on_theme_selection_changed(self) -> None:
        """Apply theme hot-reload immediately upon selection."""
        theme_code = self.theme_combo.currentData() or "light"
        get_theme_manager().set_theme(theme_code, save_preference=True)

    def _on_language_selection_changed(self) -> None:
        """Apply language hot-reload immediately upon selection and persist."""
        lang_code = self.language_combo.currentData()
        if lang_code:
            get_i18n().set_language(lang_code)
            save_language_preference(lang_code, config_path=self.config_path)

    def get_settings(self) -> dict[str, Any]:
        """Collect current form values into settings dictionary."""
        theme_val = self.theme_combo.currentData() or "light"
        lang_val = self.language_combo.currentData() or get_i18n().current_language
        raw_base_dir = self.base_dir_edit.text().strip().strip('"').strip("'")
        existing_paths = dict(self._current_settings.get("paths", {}))
        if is_incomplete_unc_path(raw_base_dir):
            prev_base = str(existing_paths.get("base_dir") or "").strip().strip('"').strip("'")
            if prev_base and not is_incomplete_unc_path(prev_base):
                norm_base_dir = normalize_cross_factory_unc_path(prev_base) if is_unc_path(prev_base) else prev_base
            else:
                norm_base_dir = DEFAULT_SETTINGS["paths"]["base_dir"]
        elif not raw_base_dir:
            norm_base_dir = DEFAULT_SETTINGS["paths"]["base_dir"]
        else:
            norm_base_dir = normalize_cross_factory_unc_path(raw_base_dir) if is_unc_path(raw_base_dir) else raw_base_dir
        existing_paths.update({
            "base_dir": norm_base_dir,
            "fix_serial_path": self.fs_path_edit.text().strip(),
            "reports_dir": self.reports_dir_edit.text().strip(),
            "shared_db_path": self.shared_db_edit.text().strip(),
            "update_dir": self.update_dir_edit.text().strip(),
            "default_model": self.default_model_combo.currentText().strip(),
        })
        merged = dict(self._current_settings) if isinstance(self._current_settings, dict) else {}
        merged.update({
            "tc14": {
                "base_url": self.tc_url_edit.text().strip(),
                "username": self.tc_user_edit.text().strip(),
                "password": self.tc_pass_edit.text().strip(),
                "browser": self.tc_browser_combo.currentText().strip(),
                "headless": self.tc_headless_check.isChecked(),
                "timeout": self.tc_timeout_spin.value(),
            },
            "sap": {
                "system_id": self.sap_system_edit.text().strip(),
                "client": self.sap_client_edit.text().strip(),
                "username": self.sap_user_edit.text().strip(),
                "password": self.sap_pass_edit.text(),
                "language": self.sap_lang_edit.text().strip(),
                "plant": self.sap_plant_edit.text().strip(),
                "bom_usage": self.sap_usage_edit.text().strip(),
                "alternative": self.sap_alt_edit.text().strip(),
                "saplogon_path": self.sap_path_edit.text().strip(),
            },
            "paths": existing_paths,
            "email": {
                "test_mode": self.email_test_mode_chk.isChecked(),
                "test_recipient": self.email_test_recipient_edit.text().strip(),
                "default_sender": self.email_sender_edit.text().strip(),
            },
            "templates": {
                "dict_path": self.dict_path_edit.text().strip(),
                "member_template": self.member_tmpl_edit.text().strip(),
                "master_template": self.master_tmpl_edit.text().strip(),
            },
            "ui": {
                "theme": theme_val,
                "language": lang_val,
            },
            "theme": theme_val,
            "language": lang_val,
        })
        return merged

    def load_from_file(self) -> None:
        """Load settings from JSON config file if present, else use defaults."""
        if self.config_path.exists():
            try:
                with open(self.config_path, "r", encoding="utf-8") as fp:
                    data = json.load(fp)
                self.load_settings(data)
                self._auto_sync_sap_preset_with_language()
                logger.info("Đã nạp cấu hình hệ thống từ: %s", self.config_path)
                return
            except Exception as exc:
                logger.warning("Không thể đọc tệp cấu hình %s: %s", self.config_path, exc)
        self.load_settings(DEFAULT_SETTINGS)
        self._auto_sync_sap_preset_with_language()

    def save_and_close(self) -> None:
        """Save settings to config file and emit signal."""
        cfg = self.get_settings()
        try:
            try:
                theme_val = cfg.get("theme") or cfg.get("ui", {}).get("theme", "light")
                get_theme_manager().set_theme(theme_val, save_preference=True)
            except Exception as theme_err:
                logger.debug("Theme setting skipped: %s", theme_err)
            try:
                lang_val = cfg.get("language") or cfg.get("ui", {}).get("language", "vi")
                get_i18n().set_language(lang_val)
            except Exception as lang_err:
                logger.debug("Language setting skipped: %s", lang_err)
            eff_base_dir = str((cfg.get("paths") or {}).get("base_dir") or "")
            if eff_base_dir and eff_base_dir != self.base_dir_edit.text().strip():
                self.base_dir_edit.blockSignals(True)
                self.base_dir_edit.setText(eff_base_dir)
                self.base_dir_edit.blockSignals(False)
            if not is_protected_repo_settings_path(self.config_path):
                self.config_path.parent.mkdir(parents=True, exist_ok=True)
                tmp_file = self.config_path.with_name(
                    f".{self.config_path.name}.{os.getpid()}.{threading.get_ident()}.tmp"
                )
                try:
                    with open(tmp_file, "w", encoding="utf-8") as fp:
                        json.dump(cfg, fp, indent=2, ensure_ascii=False)
                    tmp_file.replace(self.config_path)
                finally:
                    if safe_exists(tmp_file):
                        try:
                            tmp_file.unlink()
                        except OSError:
                            pass
                logger.info("Đã lưu cấu hình hệ thống vào: %s", self.config_path)
            self._current_settings = cfg
            self.settings_saved.emit(cfg)
            if self.isVisible():
                QMessageBox.information(self, t("settings.msg.save_title"), t("settings.msg.save_success"))
            self.accept()
        except Exception as exc:
            logger.error("Failed to write config file %s: %s", self.config_path, exc)
            QMessageBox.critical(
                self,
                t("settings.msg.save_error_title"),
                t("settings.msg.save_error_body", error=sanitize_error_for_user(exc, "ERR_CFG_SAVE")),
            )

    def reset_to_defaults(self) -> None:
        """Reset form fields to hardcoded defaults."""
        reply = QMessageBox.question(
            self,
            t("msg.confirm.reset_settings_title"),
            t("msg.confirm.reset_settings_body"),
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
        )
        if reply == QMessageBox.StandardButton.Yes:
            self.load_settings(DEFAULT_SETTINGS)

    # =========================================================================
    # File Dialog Helpers & Connectivity Tests
    # =========================================================================

    def _browse_saplogon(self) -> None:
        path, _ = QFileDialog.getOpenFileName(
            self,
            t("settings.sap.browse_saplogon_title"),
            safe_dialog_start_dir(self.sap_path_edit.text()),
            t("settings.sap.filter_exe"),
        )
        if path:
            self.sap_path_edit.setText(path)

    def _browse_fix_serial(self) -> None:
        path, _ = QFileDialog.getOpenFileName(
            self,
            t("settings.paths.browse_fs_title"),
            safe_dialog_start_dir(self.fs_path_edit.text()),
            t("common.filter_excel_all"),
        )
        if path:
            self.fs_path_edit.setText(path)

    def _browse_shared_db(self) -> None:
        path, _ = QFileDialog.getOpenFileName(
            self,
            t("settings.paths.browse_db_title"),
            safe_dialog_start_dir(self.shared_db_edit.text()),
            t("settings.paths.filter_sqlite"),
        )
        if path:
            self.shared_db_edit.setText(path)

    def _browse_dir(self, line_edit: QLineEdit, title: str) -> None:
        folder = QFileDialog.getExistingDirectory(self, title, safe_dialog_start_dir(line_edit.text()))
        if folder:
            line_edit.setText(folder)

    def _test_tc_connection(self) -> None:
        """Check accessibility of TC14 URL."""
        import urllib.request

        url = self.tc_url_edit.text().strip()
        try:
            req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
            with urllib.request.urlopen(req, timeout=5) as response:
                status_code = response.getcode()
            if status_code in (200, 301, 302):
                QMessageBox.information(
                    self,
                    t("settings.tc14.msg_ok_title"),
                    t("settings.tc14.msg_ok_body", url=url, code=status_code),
                )
            else:
                QMessageBox.warning(
                    self,
                    t("settings.tc14.msg_ok_title"),
                    t("settings.tc14.msg_warn_body", code=status_code),
                )
        except Exception as exc:
            QMessageBox.critical(
                self,
                t("msg.error.tc_connect_failed_title"),
                t(
                    "msg.error.tc_connect_failed_body",
                    url=url,
                    error=sanitize_error_for_user(exc, "ERR_TC_CONN"),
                ),
            )

    def _test_sap_connection(self) -> None:
        """Check SAP logon executable existence or COM scripting status."""
        try:
            from src.automation.sap.connection import (
                ensure_sap_scripting_registry_configured,
                resolve_saplogon_executable,
            )

            ensure_sap_scripting_registry_configured()
            sap_exe = resolve_saplogon_executable(self.sap_path_edit.text().strip())
        except Exception:
            sap_exe = self.sap_path_edit.text().strip()

        if os.path.exists(sap_exe):
            if sap_exe != self.sap_path_edit.text().strip():
                self.sap_path_edit.setText(sap_exe)
            QMessageBox.information(
                self,
                t("settings.sap.msg_ok_title"),
                t(
                    "settings.sap.msg_ok_body",
                    path=sap_exe,
                    system_id=self.sap_system_edit.text(),
                    plant=self.sap_plant_edit.text(),
                ),
            )
        else:
            QMessageBox.warning(
                self,
                t("msg.error.sap_not_found_title"),
                t("msg.error.sap_not_found_body", path=sap_exe),
            )
