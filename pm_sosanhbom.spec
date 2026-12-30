# -*- mode: python ; coding: utf-8 -*-
# PyInstaller spec file for SSBOM Manager

from pathlib import Path
from PyInstaller.utils.hooks import collect_submodules

block_cipher = None
project_root = Path.cwd()

hidden_imports = [
    "PyQt6",
    "PyQt6.QtCore",
    "PyQt6.QtGui",
    "PyQt6.QtWidgets",
    "openpyxl",
    "openpyxl.styles",
    "openpyxl.utils",
    "win32com",
    "win32com.client",
    "pythoncom",
    "pandas",
    "selenium",
    "selenium.webdriver",
    "selenium.webdriver.edge",
    "selenium.webdriver.chrome",
    "psutil",
    "src",
    "src.core",
    "src.core.cttt_total_analyzer",
    "src.core.dual_write_sqlite",
    "src.core.excel_com",
    "src.core.leader_models",
    "src.core.member_workbook_parser",
    "src.core.number_utils",
    "src.core.rev_list_comparator",
    "src.core.tc24_roundtrip",
    "src.automation",
    "src.automation.sap",
    "src.automation.tc14",
    "src.automation.tc2412",
    "src.automation.tc2412.second_source",
    "src.ui",
    "src.gui",
    "src.gui.async_scan",
    "src.gui.bom_batch_update_dialog",
    "src.gui.bom_undo_dialog",
    "src.gui.cttt_total_quick_view_dialog",
    "src.gui.guide_panel",
    "src.gui.leader_email_dialog",
    "src.gui.leader_widgets",
    "src.gui.rev_list_compare_dialog",
    "src.gui.rule_set_confirm_dialog",
    "src.gui.styles.widgets",
    "src.services",
    "src.services.bom_batch_update",
    "src.services.bom_source_undo",
    "src.services.bom_workspace_router",
    "src.services.guide_topics",
    "src.reporting",
    "src.reporting.form_ssbom_builder",
    "sqlite3",
]

datas = [
    ("locales", "locales"),
    ("update_sources.default.json", "."),
    ("src/gui/assets", "src/gui/assets"),
    ("src/gui/styles", "src/gui/styles"),
    ("assets", "assets"),
    ("release.json", "."),
    ("config", "config"),
    ("docs/HUONG_DAN_SU_DUNG.html", "docs"),
    ("form_ssbom.xlsm", "."),
    ("formnguoidung.xlsm", "."),
]

a = Analysis(
    ["src/gui/app.py"],
    pathex=[str(project_root)],
    binaries=[],
    datas=datas,
    hiddenimports=hidden_imports,
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=["tkinter", "matplotlib", "scipy", "notebooklm"],
    win_no_prefer_redirects=False,
    win_private_assemblies=False,
    cipher=block_cipher,
    noarchive=True,
)

pyz = PYZ(a.pure, a.zipped_data, cipher=block_cipher)

exe = EXE(
    pyz,
    a.scripts,
    [],
    exclude_binaries=True,
    name="SSBOM_Portable",
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,
    console=False,
    icon="assets/icon.ico",
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
)

coll = COLLECT(
    exe,
    a.binaries,
    a.zipfiles,
    a.datas,
    strip=False,
    upx=False,
    upx_exclude=[],
    name="SSBOM_Portable",
)

