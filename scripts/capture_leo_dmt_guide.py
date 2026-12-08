"""Isolated End-to-End & Dialog Screenshot Capture Engine for Leo DMT (v1.2.5).

STRICT ZERO-TOUCH INVARIANT:
  - Reads source Leo DMT files strictly 1-way into `sample_data/leo_dmt_doc_sandbox/`.
  - Redirects `SSBOM_BASE_DIR`, `cwd`, `settings.json`, `ssbom_master.db`, and
    templates into the sandbox before driving PyQt6 and private Excel COM.
  - Never modifies NAS source files, shared LAN DB/templates, or repo `config/settings.json`.
  - Masks all TC24/SAP credentials and emails before saving PNGs to `docs/images/`.

Usage:
  python scripts/capture_leo_dmt_guide.py [prep|e2e|tools|excel|extra|i18n|all]
"""

from __future__ import annotations

import argparse
import collections
import datetime
import json
import os
import re
import shutil
import sys
import time
import traceback
import warnings
import zipfile
from pathlib import Path
from typing import Any, Callable

warnings.filterwarnings("ignore")

ROOT = Path(__file__).resolve().parent.parent
SANDBOX = ROOT / "sample_data" / "leo_dmt_doc_sandbox"
INPUTS = SANDBOX / "_inputs"
RUN_DIR = SANDBOX / "run"
UPDATE_DEMO_DIR = SANDBOX / "update_demo" / "T10C213NL1"
FILTER_DEMO_DIR = SANDBOX / "filter_demo"
SANDBOX_CFG_DIR = SANDBOX / "config"
SANDBOX_CFG = SANDBOX_CFG_DIR / "settings.json"
SANDBOX_DATA_DIR = SANDBOX / "data"
SANDBOX_DB = SANDBOX_DATA_DIR / "ssbom_master.db"
SANDBOX_TMPL_DIR = SANDBOX / "templates"
METRICS_PATH = SANDBOX / "capture_metrics.json"
OUT_IMAGES = ROOT / "docs" / "images"
REPO_CFG = ROOT / "config" / "settings.json"

NAS_LEO_DMT = Path(
    r"\\fstvn01\Data\10_Production Engineering Department(製造技術部)\02.製造技術課"
    r"\PE Dept\4A. QUAN LY BOM-TDTK-BOM管理-設計変更\SO SANH PLM-CTTT-R3\LEO\DMT_BOM"
)
NAS_COMMON_PE = Path(
    r"\\fstvn01\Data\00_KDTVN Common(KDTVN共通)\⑤Production Engineering(製造技術)"
    r"\Hang muc can luu\Vinh\Pm_sosanhBOM"
)

MACHINE_PRT = "T10C213NL1"
MACHINE_MFP = "T10C2D3NL1"
MODEL_PROJECT = "Leo"
REV_LIST_LOCAL_NAME = "Leo_DMT_Rev_List_Rev02.xlsx"

if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

# Force isolated environment before importing any src.* module
SANDBOX.mkdir(parents=True, exist_ok=True)
os.environ["SSBOM_BASE_DIR"] = str(SANDBOX)
os.environ["QT_QPA_PLATFORM"] = "windows"
os.environ["SSBOM_DISABLE_EXCEL_COM"] = "0"


def assert_safe_local_path(target: Path | str) -> Path:
    """Fail-closed write guard forbidding any write outside SANDBOX or docs/images."""
    s = str(target)
    if "fstvn01" in s.lower() or s.startswith("\\\\"):
        raise RuntimeError(f"BLOCKED UNSAFE NETWORK WRITE TARGET: {target}")
    resolved = Path(target).resolve()
    allowed = (SANDBOX.resolve(), OUT_IMAGES.resolve())
    if not any(resolved == a or a in resolved.parents for a in allowed):
        raise RuntimeError(f"BLOCKED WRITE OUTSIDE SANDBOX/DOCS: {resolved}")
    return resolved


def write_sandbox_settings(theme: str = "light", language: str = "vi") -> None:
    """Write an isolated, credential-masked settings.json inside SANDBOX."""
    SANDBOX_CFG_DIR.mkdir(parents=True, exist_ok=True)
    cfg = {
        "tc14": {
            "base_url": "http://tcmp3gwb:3000/",
            "username": "<tài khoản TC24>",
            "password": "********",
            "browser": "edge",
            "headless": True,
            "timeout": 30,
        },
        "sap": {
            "system_id": "P1J(ERP60-AWS)-VN",
            "client": "100",
            "username": "<tài khoản SAP>",
            "password": "********",
            "language": "EN",
            "plant": "2200",
            "bom_usage": "pp01",
            "alternative": "01",
            "saplogon_path": r"C:\Program Files (x86)\SAP\FrontEnd\SAPgui\saplogon.exe",
        },
        "paths": {
            "base_dir": str(RUN_DIR),
            "fix_serial_path": str(SANDBOX / "FIX_SERIAL_DLTOOL_VER010.xls"),
            "reports_dir": str(SANDBOX / "Reports"),
            "default_model": MODEL_PROJECT,
            "shared_db_path": str(SANDBOX_DB),
            "member_excel_path": str(SANDBOX_TMPL_DIR / "Danhsachthanhvien.xlsx"),
            "update_dir": str(SANDBOX / "release_update"),
        },
        "email": {
            "test_mode": True,
            "test_recipient": "test_reviewer@company.local",
            "default_sender": "pe_leader@company.local",
        },
        "templates": {
            "dict_path": str(SANDBOX_TMPL_DIR / "file_loaimay_nhommail.xlsx"),
            "member_template": str(SANDBOX_TMPL_DIR / "formnguoidung.xlsm"),
            "master_template": str(SANDBOX_TMPL_DIR / "form_ssbom.xlsm"),
        },
        "ui": {
            "theme": theme,
            "language": language,
        },
        "project_configs": {},
    }
    assert_safe_local_path(SANDBOX_CFG)
    SANDBOX_CFG.write_text(json.dumps(cfg, ensure_ascii=False, indent=2), encoding="utf-8")


def prepare_sandbox_inputs(force_recopy: bool = False) -> dict[str, Any]:
    """One-way read-only copy of real Leo DMT files & local templates into SANDBOX."""
    SANDBOX.mkdir(parents=True, exist_ok=True)
    SANDBOX_DATA_DIR.mkdir(parents=True, exist_ok=True)
    SANDBOX_TMPL_DIR.mkdir(parents=True, exist_ok=True)
    SANDBOX_CFG_DIR.mkdir(parents=True, exist_ok=True)
    RUN_DIR.mkdir(parents=True, exist_ok=True)
    OUT_IMAGES.mkdir(parents=True, exist_ok=True)

    # Local templates & DB cache
    tmpl_copies = [
        (ROOT / "form_ssbom.xlsm", SANDBOX_TMPL_DIR / "form_ssbom.xlsm"),
        (ROOT / "formnguoidung.xlsm", SANDBOX_TMPL_DIR / "formnguoidung.xlsm"),
        (ROOT / "formnguoidung.xlsm", SANDBOX / "formnguoidung.xlsm"),
        (ROOT / "formnguoidung.xlsm", RUN_DIR / "formnguoidung.xlsm"),
        (ROOT / "form_ssbom.xlsm", SANDBOX / "form_ssbom.xlsm"),
        (ROOT / "config" / "loaimay_cache.json", SANDBOX_CFG_DIR / "loaimay_cache.json"),
        (ROOT / "data" / "ssbom_master_cache.db", SANDBOX_DB),
    ]
    for src, dst in tmpl_copies:
        assert_safe_local_path(dst)
        if src.is_file() and (force_recopy or not dst.exists() or dst.stat().st_size == 0):
            dst.parent.mkdir(parents=True, exist_ok=True)
            shutil.copy2(src, dst)

    # Read-only copy of NAS dictionary & member list if not already staged
    for fname in ("file_loaimay_nhommail.xlsx", "Danhsachthanhvien.xlsx"):
        dst = SANDBOX_TMPL_DIR / fname
        assert_safe_local_path(dst)
        if force_recopy or not dst.exists():
            src = NAS_COMMON_PE / fname
            if src.is_file():
                shutil.copy2(src, dst)

    # Also stage local copy of ssbom_master_cache.db path used by managers
    cache_copy = SANDBOX_DATA_DIR / "ssbom_master_cache.db"
    assert_safe_local_path(cache_copy)
    if force_recopy or not cache_copy.exists():
        shutil.copy2(SANDBOX_DB, cache_copy)

    # 1-way copy of Leo DMT sample machines T10C213NL1 (LeoPRT) & T10C2D3NL1 (LeoMFP)
    copy_map = [
        # T10C213NL1 (LeoPRT)
        (NAS_LEO_DMT / "LeoPRT/backup_before_leoprt_filter/PLM_T10C213NL1.xlsx",
         INPUTS / MACHINE_PRT / "PLM_T10C213NL1_raw.xlsx"),
        (NAS_LEO_DMT / "LeoPRT/DMT/2026.11/T10C213NL1/capnhat/old/PLM_T10C213NL1.xlsx",
         INPUTS / MACHINE_PRT / "PLM_T10C213NL1_1311.xlsx"),
        (NAS_LEO_DMT / "LeoPRT/DMT/2026.11/T10C213NL1/capnhat/old/PLM_T10C213NL1_20261119_174653.xlsx",
         INPUTS / MACHINE_PRT / "PLM_T10C213NL1_1911.xlsx"),
        (NAS_LEO_DMT / "LeoPRT/DMT/2026.11/T10C213NL1/capnhat/old/R3_T10C213NL1_13_11_2026.xls",
         INPUTS / MACHINE_PRT / "R3_T10C213NL1_13_11_2026.xls"),
        (NAS_LEO_DMT / "LeoPRT/DMT/2026.11/T10C213NL1/capnhat/old/R3_T10C213NL1_19_11_2026.xls",
         INPUTS / MACHINE_PRT / "R3_T10C213NL1_19_11_2026.xls"),
        (NAS_LEO_DMT / "LeoPRT/DMT/2026.11/T10C213NL1/BOM_T10C213NL1.xlsm",
         INPUTS / MACHINE_PRT / "BOM_T10C213NL1_nas.xlsm"),
        (NAS_LEO_DMT / "LeoPRT/DMT/2026.11/T10C213NL1/.ssbom_project.json",
         INPUTS / MACHINE_PRT / ".ssbom_project.json"),
        # T10C2D3NL1 (LeoMFP)
        (NAS_LEO_DMT / "LeoPRT/backup_before_leomfp_filter/PLM_T10C2D3NL1.xlsx",
         INPUTS / MACHINE_MFP / "PLM_T10C2D3NL1_raw.xlsx"),
        (NAS_LEO_DMT / "LeoMFP/DMT/2026.11/T10C2D3NL1/capnhat/old/PLM_T10C2D3NL1.xlsx",
         INPUTS / MACHINE_MFP / "PLM_T10C2D3NL1_1311.xlsx"),
        (NAS_LEO_DMT / "LeoMFP/DMT/2026.11/T10C2D3NL1/capnhat/old/PLM_T10C2D3NL1_20261120_094825.xlsx",
         INPUTS / MACHINE_MFP / "PLM_T10C2D3NL1_1911.xlsx"),
        (NAS_LEO_DMT / "LeoMFP/DMT/2026.11/T10C2D3NL1/capnhat/old/R3_T10C2D3NL1_13_11_2026.xls",
         INPUTS / MACHINE_MFP / "R3_T10C2D3NL1_13_11_2026.xls"),
        (NAS_LEO_DMT / "LeoMFP/DMT/2026.11/T10C2D3NL1/capnhat/old/R3_T10C2D3NL1_19_11_2026.xls",
         INPUTS / MACHINE_MFP / "R3_T10C2D3NL1_19_11_2026.xls"),
        (NAS_LEO_DMT / "LeoMFP/DMT/2026.11/T10C2D3NL1/BOM_T10C2D3NL1.xlsm",
         INPUTS / MACHINE_MFP / "BOM_T10C2D3NL1_nas.xlsm"),
        (NAS_LEO_DMT / "LeoMFP/DMT/2026.11/T10C2D3NL1/.ssbom_project.json",
         INPUTS / MACHINE_MFP / ".ssbom_project.json"),
        # Design Rev List
        (NAS_LEO_DMT / "Leo DMT生産　Rev List_Rev02 .xlsx",
         INPUTS / REV_LIST_LOCAL_NAME),
    ]
    for src, dst in copy_map:
        assert_safe_local_path(dst)
        if force_recopy or not dst.exists():
            dst.parent.mkdir(parents=True, exist_ok=True)
            shutil.copy2(src, dst)

    # Member xlsm packages for both machines
    for mach, rel_pt in (
        (MACHINE_PRT, "LeoPRT/DMT/2026.11/T10C213NL1/phutrach"),
        (MACHINE_MFP, "LeoMFP/DMT/2026.11/T10C2D3NL1/phutrach"),
    ):
        dst_pt = INPUTS / mach / "phutrach"
        dst_pt.mkdir(parents=True, exist_ok=True)
        for src_f in sorted((NAS_LEO_DMT / rel_pt).glob("*.xlsm")):
            dst_f = dst_pt / src_f.name
            assert_safe_local_path(dst_f)
            if force_recopy or not dst_f.exists():
                shutil.copy2(src_f, dst_f)

    write_sandbox_settings()
    metrics = load_metrics()
    metrics["prepared_at"] = datetime.datetime.now().isoformat(timespec="seconds")
    metrics["nas_rev_list"] = str(INPUTS / REV_LIST_LOCAL_NAME)
    save_metrics(metrics)
    return metrics


def load_metrics() -> dict[str, Any]:
    if METRICS_PATH.exists():
        try:
            return json.loads(METRICS_PATH.read_text(encoding="utf-8"))
        except Exception:
            pass
    return {}


def save_metrics(data: dict[str, Any]) -> None:
    assert_safe_local_path(METRICS_PATH)
    METRICS_PATH.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")


def patch_module_defaults() -> None:
    """Redirect any fallback module-level UNC constants strictly to SANDBOX."""
    import src.core.bom_filter_manager as bfm
    import src.core.member_database as mdb
    import src.gui.plm_download_dialog as pdd
    import src.gui.settings_dialog as sd
    import src.services.machine_dict_service as mds

    bfm.DEFAULT_SHARED_DB_PATH = str(SANDBOX_DB)
    mdb.DEFAULT_SHARED_DB_PATH = str(SANDBOX_DB)
    if hasattr(mdb, "DEFAULT_MEMBER_EXCEL_PATH"):
        mdb.DEFAULT_MEMBER_EXCEL_PATH = str(SANDBOX_TMPL_DIR / "Danhsachthanhvien.xlsx")
    mds.DEFAULT_DICT_PATH = str(SANDBOX_TMPL_DIR / "file_loaimay_nhommail.xlsx")
    sd.DEFAULT_DICT_PATH = str(SANDBOX_TMPL_DIR / "file_loaimay_nhommail.xlsx")
    sd.DEFAULT_MEMBER_TEMPLATE = str(SANDBOX_TMPL_DIR / "formnguoidung.xlsm")
    sd.DEFAULT_MASTER_TEMPLATE = str(SANDBOX_TMPL_DIR / "form_ssbom.xlsm")
    pdd._REPO_SETTINGS_FILE = SANDBOX_CFG
    pdd.DEFAULT_CONFIG_PATH = SANDBOX_CFG


def count_excel_data_rows(xlsx_path: Path) -> int:
    """Count non-empty data rows handling TC24 <dimension ref='A1'/> quirks."""
    import openpyxl

    wb = openpyxl.load_workbook(xlsx_path, read_only=True, data_only=True)
    ws = wb.worksheets[0]
    ws.reset_dimensions()
    cnt = sum(1 for row in ws.iter_rows(min_row=2, values_only=True) if any(v is not None and str(v).strip() for v in row))
    wb.close()
    return cnt


def bom_report(path: Path) -> dict[str, Any]:
    import openpyxl

    info: dict[str, Any] = {
        "name": path.name,
        "bytes": path.stat().st_size,
        "has_vba": False,
        "pivot_tables": 0,
        "sheets": [],
    }
    with zipfile.ZipFile(path) as z:
        names = z.namelist()
        info["has_vba"] = "xl/vbaProject.bin" in names
        info["pivot_tables"] = sum(1 for n in names if n.startswith("xl/pivotTables/pivotTable"))
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    info["sheets"] = wb.sheetnames
    info["sheet_count"] = len(wb.sheetnames)
    wb.close()
    return info


# ---------------------------------------------------------------------------
# PyQt6 Automation & Screenshot Helpers
# ---------------------------------------------------------------------------

LOG_ENTRIES: list[tuple[str, str, str]] = []
DIALOG_QUEUE: list[tuple[str, Callable[[Any], None] | None]] = []
FILE_QUEUE: list[str] = []


def wait_ms(ms: int) -> None:
    from PyQt6.QtCore import QEventLoop, QTimer
    from PyQt6.QtWidgets import QApplication

    loop = QEventLoop()
    QTimer.singleShot(ms, loop.quit)
    loop.exec()
    for _ in range(3):
        QApplication.processEvents()


def wait_until(cond: Callable[[], bool], timeout_s: float = 120.0, poll_ms: int = 250) -> bool:
    t0 = time.time()
    while time.time() - t0 < timeout_s:
        if cond():
            wait_ms(200)
            return True
        wait_ms(poll_ms)
    return cond()


def _redact_text(text: str) -> str:
    repl = [
        (r"vinh\.bd@dtvn\.kyocera\.com", "pe_leader@company.local"),
        (r"vn_pe03@dtvn\.kyocera\.com", "pe_group@company.local"),
        (r"son\.nv@dtvn\.kyocera\.com", "member_pe1@company.local"),
        (r"loc\.td@dtvn\.kyocera\.com", "member_pe2@company.local"),
        (r"manager@dtvn\.kyocera\.com", "pe_manager@company.local"),
        (r"[A-Za-z0-9._%+-]+@dtvn\.kyocera\.com", "pe_user@company.local"),
        (r"[A-Za-z0-9._%+-]+@kdcf\.onmicrosoft\.com", "pe_group@company.local"),
        (r"\bvn_pe02\b", "<tài khoản TC24>"),
        (r"\bv130474\b", "<tài khoản SAP>"),
    ]
    out = text
    for pat, sub in repl:
        out = re.sub(pat, sub, out, flags=re.IGNORECASE)
    return out


def mask_secrets(widget: Any) -> None:
    """Redact credentials, password fields, and emails across child widgets before grab."""
    from PyQt6.QtWidgets import QComboBox, QLineEdit, QPlainTextEdit, QTextBrowser, QTextEdit

    for e in widget.findChildren(QLineEdit):
        if e.echoMode() != QLineEdit.EchoMode.Normal:
            e.setText("********")
        else:
            red = _redact_text(e.text())
            if red != e.text():
                e.setText(red)
    for c in widget.findChildren(QComboBox):
        for i in range(c.count()):
            txt = c.itemText(i)
            red = _redact_text(txt)
            if red != txt:
                c.setItemText(i, red)
        if c.isEditable():
            red = _redact_text(c.currentText())
            if red != c.currentText():
                c.setCurrentText(red)
    for te in widget.findChildren((QTextEdit, QTextBrowser, QPlainTextEdit)):
        try:
            html = te.toHtml() if hasattr(te, "toHtml") else ""
            if html and any(k in html.lower() for k in ("kyocera.com", "onmicrosoft.com", "vn_pe", "v130474")):
                te.setHtml(_redact_text(html))
        except Exception:
            pass


def shot(widget: Any, filename: str, w: int = 1360, h: int = 740, resize: bool = True) -> Path:
    from PyQt6.QtWidgets import QApplication

    out_path = assert_safe_local_path(OUT_IMAGES / filename)
    if resize:
        widget.resize(w, h)
    widget.show()
    wait_ms(450)
    mask_secrets(widget)
    QApplication.processEvents()
    pm = widget.grab()
    out_path.parent.mkdir(parents=True, exist_ok=True)
    pm.save(str(out_path), "PNG")
    print(f"[shot] {filename:34s} {pm.width()}x{pm.height()}", flush=True)
    return out_path


def render_msg_box(title: str, text: str, filename: str, icon: Any = None) -> None:
    from PyQt6.QtWidgets import QMessageBox

    if icon is None:
        icon = QMessageBox.Icon.Information
    box = QMessageBox(icon, title, _redact_text(text))
    box.setMinimumWidth(560)
    shot(box, filename, resize=False)
    box.close()


def install_gui_patches() -> None:
    from PyQt6.QtWidgets import QDialog, QFileDialog, QMessageBox, QTabWidget

    def rec(kind: str):
        def _f(parent, title: str = "", text: str = "", *a, **k):
            LOG_ENTRIES.append((kind, str(title), str(text)))
            if kind == "question":
                return QMessageBox.StandardButton.Yes
            return QMessageBox.StandardButton.Ok
        return _f

    QMessageBox.information = staticmethod(rec("info"))
    QMessageBox.warning = staticmethod(rec("warn"))
    QMessageBox.critical = staticmethod(rec("crit"))
    QMessageBox.question = staticmethod(rec("question"))
    QFileDialog.getOpenFileNames = staticmethod(lambda *a, **k: (list(FILE_QUEUE), ""))
    QFileDialog.getOpenFileName = staticmethod(lambda *a, **k: ((FILE_QUEUE[0] if FILE_QUEUE else ""), ""))

    def fake_exec(self: Any) -> int:
        name, setup_fn = DIALOG_QUEUE.pop(0) if DIALOG_QUEUE else ("", None)
        try:
            self.show()
            wait_ms(350)
            if setup_fn is not None:
                setup_fn(self)
                wait_ms(350)
            mask_secrets(self)
            if name:
                self.resize(min(max(self.width(), 1060), 1320), min(max(self.height(), 680), 725))
                shot(self, name, resize=False)
            if isinstance(self, QDialog) and name.endswith("_tabs__"):
                tabs = self.findChildren(QTabWidget)
                if tabs:
                    tw = tabs[0]
                    for i in range(tw.count()):
                        tw.setCurrentIndex(i)
                        shot(self, f"{name[:-7]}_tab{i}.png", resize=False)
        except Exception:
            traceback.print_exc()
        self.close()
        return 0

    QDialog.exec = fake_exec


# ---------------------------------------------------------------------------
# Part 1: Full End-to-End Leo DMT Pipeline (Step 1 -> Step 4)
# ---------------------------------------------------------------------------

def copy_real_cttt_into_member_wb(src_member_xlsm: Path, dst_member_xlsm: Path) -> int:
    """Copy real CTTT rows (and mark Q2='OK') from NAS snapshot into sandbox generated package."""
    import openpyxl

    assert_safe_local_path(dst_member_xlsm)
    wb_src = openpyxl.load_workbook(src_member_xlsm, read_only=True, data_only=True)
    ws_s = wb_src["CTTT"]
    ws_s.reset_dimensions()
    rows = []
    for r in ws_s.iter_rows(min_row=3, max_col=17, values_only=True):
        if r and len(r) >= 3 and r[2] is not None and str(r[2]).strip():
            rows.append(list(r[:16]))
    wb_src.close()

    wb_dst = openpyxl.load_workbook(dst_member_xlsm, keep_vba=True)
    ws_d = wb_dst["CTTT"]
    ws_d["Q2"].value = "OK"
    for idx, rdata in enumerate(rows, start=3):
        for col_i, val in enumerate(rdata, start=1):
            ws_d.cell(row=idx, column=col_i, value=val)
    wb_dst.save(dst_member_xlsm)
    wb_dst.close()
    return len(rows)


def read_real_cttt_tuples(src_member_xlsm: Path) -> list[tuple[str, str, str, str, float]]:
    import openpyxl

    wb = openpyxl.load_workbook(src_member_xlsm, read_only=True, data_only=True)
    ws = wb["CTTT"]
    ws.reset_dimensions()
    out: list[tuple[str, str, str, str, float]] = []
    for r in ws.iter_rows(min_row=3, max_col=6, values_only=True):
        if r and len(r) >= 3 and r[2] is not None and str(r[2]).strip():
            sub = str(r[0] or "").strip()
            page = str(r[1] or "01").strip()
            code = str(r[2]).strip()
            name = str(r[3] or "").strip()
            try:
                qty = float(r[4]) if r[4] is not None else 1.0
            except Exception:
                qty = 1.0
            out.append((sub, page, code, name, qty))
    wb.close()
    return out


def populate_member_msi_label_from_bom(member: Any, bom_path: Path) -> tuple[int, int]:
    """Read real MSI & Label 7980/7990 rows from Leo BOM workbook into Member tabs 2 & 3."""
    import openpyxl
    from PyQt6.QtWidgets import QTableWidgetItem

    wb = openpyxl.load_workbook(bom_path, read_only=True, data_only=True)
    ws = wb["MSI_7980_7990"]
    ws.reset_dimensions()

    msi_updates = 0
    for r_idx in range(2, 37):
        vals = [ws.cell(row=r_idx, column=c).value for c in range(1, 13)]
        t_row = r_idx - 2
        if t_row >= member.msi_table.rowCount():
            break
        if any(v is not None and str(v).strip() for v in vals):
            # Columns in BOM MSI sheet: barcode(0), unit_part(1), unit_name(2), 3char(3), service(4), abs(5), page(6), volt(7)...
            if vals[0] or vals[1] or vals[3]:
                msi_updates += 1
            for c_i in range(min(8, len(vals))):
                if vals[c_i] is not None:
                    item = member.msi_table.item(t_row, c_i)
                    if item:
                        item.setText(str(vals[c_i]).strip())

    # Label rows start after header 'Công đoạn quản lý' (around row 48)
    label_header_row = None
    for r_idx in range(38, 65):
        v1 = str(ws.cell(row=r_idx, column=1).value or "").strip()
        v3 = str(ws.cell(row=r_idx, column=3).value or "").strip()
        if "Công đoạn" in v1 or "7980" in v3:
            label_header_row = r_idx
            break

    label_count = 0
    if label_header_row:
        member.clear_label_table()
        for r_idx in range(label_header_row + 1, label_header_row + 25):
            vals = [ws.cell(row=r_idx, column=c).value for c in range(1, 13)]
            if not any(v is not None and str(v).strip() for v in vals):
                continue
            label_count += 1
            row_i = member.label_table.rowCount()
            member.label_table.insertRow(row_i)
            for c_i, val in enumerate(vals):
                member.label_table.setItem(
                    row_i, c_i, QTableWidgetItem("" if val is None else str(val).strip())
                )
    wb.close()
    return msi_updates, label_count


def stitch_vertical_pngs(img1_path: Path, img2_path: Path, out_path: Path) -> None:
    """Stack Tab 2 (MSI) and Tab 3 (Label 7980/7990) screenshots cleanly into one PNG."""
    from PyQt6.QtCore import Qt
    from PyQt6.QtGui import QColor, QPainter, QPixmap

    assert_safe_local_path(out_path)
    p1 = QPixmap(str(img1_path))
    p2 = QPixmap(str(img2_path))
    w = max(p1.width(), p2.width())
    gap = 8
    canvas = QPixmap(w, p1.height() + gap + p2.height())
    canvas.fill(QColor("#CBD5E1"))
    painter = QPainter(canvas)
    painter.drawPixmap(0, 0, p1)
    painter.drawPixmap(0, p1.height() + gap, p2)
    painter.end()
    canvas.save(str(out_path), "PNG")
    print(f"[shot] {out_path.name:34s} {canvas.width()}x{canvas.height()} (stitched MSI+Label)", flush=True)


def run_part_e2e(win: Any) -> dict[str, Any]:
    from PyQt6.QtWidgets import QCheckBox
    from src.gui.styles import get_theme_manager

    metrics = load_metrics()
    get_theme_manager().set_theme("light", apply_stylesheet=True)
    leader = win.leader_view
    s1, s2, s3, s4 = leader.step1_widget, leader.step2_widget, leader.step3_widget, leader.step4_widget

    if RUN_DIR.exists():
        shutil.rmtree(RUN_DIR)
    RUN_DIR.mkdir(parents=True)
    shutil.copy2(SANDBOX_TMPL_DIR / "formnguoidung.xlsm", RUN_DIR / "formnguoidung.xlsm")

    # Save initial tree snapshot for Leo into SANDBOX_DB right away or during tools;
    # Here run Step 1..Step 4 end-to-end on T10C213NL1 (LeoPRT) & T10C2D3NL1 (LeoMFP)
    win.tabs.setCurrentIndex(0)
    leader.switch_to_step(0)
    s1.edit_base_dir.setText(str(RUN_DIR))
    s1.state.base_dir = RUN_DIR
    if s1.model_combo.findText(MODEL_PROJECT) >= 0:
        s1.model_combo.setCurrentText(MODEL_PROJECT)
    else:
        s1.model_combo.setEditText(MODEL_PROJECT)
    # DMT stage (index 2: DMT)
    if s1.stage_combo.count() >= 3:
        s1.stage_combo.setCurrentIndex(2)

    s1.machine_table.setRowCount(0)
    s1._add_machine_row(code=MACHINE_PRT, note="Leo PRT (DMT EU/NL)", model_name="LeoPRT")
    s1._add_machine_row(code=MACHINE_MFP, note="Leo MFP (DMT EU/NL)", model_name="LeoMFP")
    s1._reindex_machine_stt()

    # Select the 10 real Leo engineers from DB
    prt_engs = [f.stem for f in sorted((INPUTS / MACHINE_PRT / "phutrach").glob("*.xlsm"))]
    mfp_engs = [f.stem for f in sorted((INPUTS / MACHINE_MFP / "phutrach").glob("*.xlsm"))]
    wanted_set = set(prt_engs) | set(mfp_engs)

    s1._set_all_staff_checked(False)
    for r, a in enumerate(s1.state.staff_roster):
        if a.engineer_name in wanted_set:
            chk_w = s1.staff_table.cellWidget(r, 0)
            if chk_w:
                chk = chk_w.findChild(QCheckBox)
                if chk:
                    chk.setChecked(True)
    s1.chk_only_assigned_model.setChecked(True)
    s1._filter_staff_table()
    s1.sync_state_from_ui()
    shot(win, "e01_step1_setup.png")

    s1.execute_create_folders_and_packages()
    leader.refresh_kpi_cards()
    shot(win, "e02_step1_created.png")

    dir_prt = RUN_DIR / MODEL_PROJECT / MACHINE_PRT
    dir_mfp = RUN_DIR / MODEL_PROJECT / MACHINE_MFP
    metrics["prt_generated_packages"] = sorted(p.name for p in dir_prt.glob("*.xlsm"))
    metrics["mfp_generated_packages"] = sorted(p.name for p in dir_mfp.glob("*.xlsm"))
    print(f"[e2e] Step 1 created: PRT={len(metrics['prt_generated_packages'])}, MFP={len(metrics['mfp_generated_packages'])}", flush=True)

    # ---------------- STEP 2: Import Raw PLM + SAP R3 (13/11) & Filter ----------------
    leader.switch_to_step(1)
    shot(win, "e03_step2_before.png")

    # Stage standardized 14-col PLM (unpruned) + SAP R3 (13/11) inside _inputs/_import_stage
    from src.automation.tc2412.standardizer import standardize_plm_file

    imp_stage = INPUTS / "_import_stage"
    if imp_stage.exists():
        shutil.rmtree(imp_stage)
    imp_stage.mkdir(parents=True)
    raw_prt = imp_stage / f"PLM_{MACHINE_PRT}.xlsx"
    r3_prt = imp_stage / f"R3_{MACHINE_PRT}_13_11_2026.xls"
    raw_mfp = imp_stage / f"PLM_{MACHINE_MFP}.xlsx"
    r3_mfp = imp_stage / f"R3_{MACHINE_MFP}_13_11_2026.xls"
    standardize_plm_file(
        INPUTS / MACHINE_PRT / "PLM_T10C213NL1_raw.xlsx",
        raw_prt,
        prune_electrical=False,
        validate_item_names=False,
    )
    shutil.copy2(INPUTS / MACHINE_PRT / "R3_T10C213NL1_13_11_2026.xls", r3_prt)
    standardize_plm_file(
        INPUTS / MACHINE_MFP / "PLM_T10C2D3NL1_raw.xlsx",
        raw_mfp,
        prune_electrical=False,
        validate_item_names=False,
    )
    shutil.copy2(INPUTS / MACHINE_MFP / "R3_T10C2D3NL1_13_11_2026.xls", r3_mfp)

    prt_raw_rows = count_excel_data_rows(raw_prt)
    mfp_raw_rows = count_excel_data_rows(raw_mfp)

    FILE_QUEUE[:] = [str(raw_prt), str(r3_prt), str(raw_mfp), str(r3_mfp)]
    s2._import_local_bom_files()
    wait_ms(300)
    shot(win, "e04_step2_imported.png")

    n_logs_before_flt = len(LOG_ENTRIES)
    s2.execute_bom_filtering()
    wait_ms(400)
    shot(win, "e05_step2_filtered.png")

    prt_plm_filtered = next(p for p in dir_prt.glob("PLM_*.xlsx"))
    mfp_plm_filtered = next(p for p in dir_mfp.glob("PLM_*.xlsx"))
    prt_filtered_rows = count_excel_data_rows(prt_plm_filtered)
    mfp_filtered_rows = count_excel_data_rows(mfp_plm_filtered)
    metrics["prt_plm_raw_rows"] = prt_raw_rows
    metrics["prt_plm_filtered_rows"] = prt_filtered_rows
    metrics["prt_plm_raw_bytes"] = (INPUTS / MACHINE_PRT / "PLM_T10C213NL1_raw.xlsx").stat().st_size
    metrics["prt_plm_filtered_bytes"] = prt_plm_filtered.stat().st_size
    metrics["prt_r3_bytes"] = r3_prt.stat().st_size
    metrics["mfp_plm_raw_rows"] = mfp_raw_rows
    metrics["mfp_plm_filtered_rows"] = mfp_filtered_rows
    metrics["step2_filter_logs"] = [e[2] for e in LOG_ENTRIES[n_logs_before_flt:]]
    print(f"[e2e] PLM PRT raw={prt_raw_rows} -> filtered={prt_filtered_rows}; MFP raw={mfp_raw_rows} -> filtered={mfp_filtered_rows}", flush=True)

    # ---------------- STEP 3: Member View (Nguyet_mecha1.1 live + remaining real packages) ----------------
    member = win.member_view
    # Drive Nguyet_mecha1.1.xlsm interactively in Member Workspace
    nguyet_src = INPUTS / MACHINE_PRT / "phutrach" / "Nguyet_mecha1.1.xlsm"
    nguyet_dst = dir_prt / "Nguyet_mecha1.1.xlsm"
    nguyet_rows = read_real_cttt_tuples(nguyet_src)

    win.tabs.setCurrentIndex(1)
    member.main_tab_widget.setCurrentIndex(0)
    member.open_assignment_package(nguyet_dst)
    if hasattr(member, "model_combo"):
        member.model_combo.setCurrentText(MODEL_PROJECT)
    member.clear_cttt_table()
    for sub, page, code, name, qty in nguyet_rows:
        member.add_cttt_row(
            page=page,
            part_code=code,
            part_name=name,
            quantity=qty,
            sub_unit=sub,
        )
    wait_ms(300)
    shot(win, "e07_member_entered.png")

    member.btn_self_check.click()
    wait_ms(350)
    shot(win, "e08_member_selfcheck.png")

    member.submit_data()
    wait_ms(350)
    shot(win, "e09_member_submitted.png")

    # Populate MSI + Label tabs from real BOM_T10C213NL1.xlsm for g38_member_msi_label.png
    msi_cnt, lbl_cnt = populate_member_msi_label_from_bom(
        member, INPUTS / MACHINE_PRT / "BOM_T10C213NL1_nas.xlsm"
    )
    metrics["member_msi_filled_rows"] = msi_cnt
    metrics["member_label_filled_rows"] = lbl_cnt
    # Grab ONLY member.main_tab_widget with ample height so Quick-Edit & Label sections are 100% unclipped
    tmp_msi = SANDBOX / "_tmp_tab_msi.png"
    tmp_lbl = SANDBOX / "_tmp_tab_lbl.png"
    old_tab_h = member.main_tab_widget.minimumHeight()
    member.main_tab_widget.setMinimumHeight(490)
    member.main_tab_widget.setCurrentIndex(1)
    if member.msi_table.rowCount() > 1:
        member._on_msi_table_row_selected(1, 0)
    wait_ms(350)
    mask_secrets(member.main_tab_widget)
    member.main_tab_widget.grab().save(str(tmp_msi), "PNG")
    member.main_tab_widget.setCurrentIndex(2)
    wait_ms(350)
    mask_secrets(member.main_tab_widget)
    member.main_tab_widget.grab().save(str(tmp_lbl), "PNG")
    member.main_tab_widget.setMinimumHeight(old_tab_h)
    stitch_vertical_pngs(tmp_msi, tmp_lbl, OUT_IMAGES / "g38_member_msi_label.png")
    member.main_tab_widget.setCurrentIndex(0)

    # Copy real CTTT data & Q2=OK for the remaining 8 PRT and all 10 MFP engineers
    prt_row_counts: dict[str, int] = {"Nguyet_mecha1.1": len(nguyet_rows)}
    for eng in prt_engs:
        if eng == "Nguyet_mecha1.1":
            continue
        cnt = copy_real_cttt_into_member_wb(INPUTS / MACHINE_PRT / "phutrach" / f"{eng}.xlsm", dir_prt / f"{eng}.xlsm")
        prt_row_counts[eng] = cnt
    mfp_row_counts: dict[str, int] = {}
    for eng in mfp_engs:
        cnt = copy_real_cttt_into_member_wb(INPUTS / MACHINE_MFP / "phutrach" / f"{eng}.xlsm", dir_mfp / f"{eng}.xlsm")
        mfp_row_counts[eng] = cnt
    metrics["prt_member_rows"] = prt_row_counts
    metrics["prt_member_total_rows"] = sum(prt_row_counts.values())
    metrics["mfp_member_rows"] = mfp_row_counts
    metrics["mfp_member_total_rows"] = sum(mfp_row_counts.values())

    # Switch back to Leader Step 3 -> scan & consolidate
    win.tabs.setCurrentIndex(0)
    leader.switch_to_step(2)
    s3.scan_submissions()
    wait_ms(350)
    shot(win, "e11_step3_all_ok.png")
    s3.execute_consolidation()
    wait_ms(300)
    metrics["step3_consolidated_total"] = len(s3.state.consolidated_cttt)
    print(
        f"[e2e] Step 3 consolidated: total={metrics['step3_consolidated_total']}, PRT={metrics['prt_member_total_rows']}, MFP={metrics['mfp_member_total_rows']}",
        flush=True,
    )

    # ---------------- STEP 4: Generate MFP first so e13 shows 1 Pending + 1 Created on Kanban, then PRT -> e14 ----------------
    leader.switch_to_step(3)
    s4.refresh_kanban_board()
    wait_ms(300)
    idx_mfp = s4.combo_active_machine.findText(MACHINE_MFP)
    if idx_mfp >= 0:
        s4.combo_active_machine.setCurrentIndex(idx_mfp)
    bom_mfp = s4.generate_master_bom_file()
    wait_ms(400)
    # Switch active machine to T10C213NL1 (still Pending) so Kanban shows 1 Pending + 1 Created in e13!
    idx_prt = s4.combo_active_machine.findText(MACHINE_PRT)
    if idx_prt >= 0:
        s4.combo_active_machine.setCurrentIndex(idx_prt)
    s4.refresh_kanban_board()
    wait_ms(350)
    shot(win, "e13_step4_before.png")

    bom_prt = s4.generate_master_bom_file()
    wait_ms(450)
    s4.refresh_kanban_board()
    if idx_prt >= 0:
        s4.combo_active_machine.setCurrentIndex(idx_prt)
    wait_ms(350)
    shot(win, "e14_step4_generated.png")

    metrics["e2e_bom_prt_bytes"] = bom_prt.stat().st_size if bom_prt and bom_prt.exists() else 0
    metrics["e2e_bom_mfp_bytes"] = bom_mfp.stat().st_size if bom_mfp and bom_mfp.exists() else 0
    metrics["e2e_bom_prt_info"] = bom_report(bom_prt) if bom_prt and bom_prt.exists() else {}

    # Also capture Dark Theme & Step 4 Email 2-Tier Panel here while full state is live
    if hasattr(s4, "toggle_mail_expand"):
        s4.toggle_mail_expand()
        wait_ms(350)
        shot(win, "g40_step4_email_2tier.png")
        s4.toggle_mail_expand()
        wait_ms(250)

    # Dark Theme screenshots (g25, g26)
    get_theme_manager().set_theme("dark", apply_stylesheet=True)
    leader.switch_to_step(0)
    wait_ms(500)
    shot(win, "g25_dark_step1.png")
    leader.switch_to_step(3)
    wait_ms(500)
    shot(win, "g26_dark_step4.png")
    get_theme_manager().set_theme("light", apply_stylesheet=True)
    wait_ms(400)

    save_metrics(metrics)
    return metrics


# ---------------------------------------------------------------------------
# Part 2: Tools, BOM Update (13/11 -> 19/11), Discrepancy Filter, Rev_List Inject
# ---------------------------------------------------------------------------

def run_part_tools(win: Any) -> dict[str, Any]:
    from PyQt6.QtCore import Qt
    from PyQt6.QtWidgets import QMessageBox
    from src.core.bom_filter_manager import BOMFilterManager
    from src.core.member_database import MemberDatabaseManager
    from src.core.rev_list_comparator import inject_rev_list_sheet_into_bom
    from src.gui.bom_filter_dialog import BOMFilterConfigDialog
    from src.gui.bom_undo_dialog import BomSourceUndoDialog
    from src.gui.bom_update_dialog import BOMUpdateDialog
    from src.gui.bom_visual_builder_dialog import BOMVisualRuleBuilderDialog
    from src.gui.cttt_total_quick_view_dialog import CtttTotalQuickViewDialog
    from src.gui.leader_view import ResumeProjectDialog
    from src.gui.member_roster_dialog import MemberRosterDialog
    from src.gui.pcd_plan_dialog import PCDPlanScanDialog
    from src.gui.plm_download_dialog import BOMScanDialog, PLMDownloadDialog
    from src.gui.rev_list_compare_dialog import RevListCompareDialog
    from src.gui.standalone_bom_filter_dialog import StandaloneBOMFilterDialog

    metrics = load_metrics()
    leader = win.leader_view
    s1, s2, s4 = leader.step1_widget, leader.step2_widget, leader.step4_widget
    dir_prt = RUN_DIR / MODEL_PROJECT / MACHINE_PRT
    dir_mfp = RUN_DIR / MODEL_PROJECT / MACHINE_MFP
    rev_file = INPUTS / REV_LIST_LOCAL_NAME

    if not s1.state.machines:
        s1.edit_base_dir.setText(str(RUN_DIR))
        s1.state.base_dir = RUN_DIR
        if s1.model_combo.findText(MODEL_PROJECT) >= 0:
            s1.model_combo.setCurrentText(MODEL_PROJECT)
        if s1.stage_combo.count() >= 3:
            s1.stage_combo.setCurrentIndex(2)
        s1.machine_table.setRowCount(0)
        s1._add_machine_row(code=MACHINE_PRT, note="Leo PRT (DMT EU/NL)", model_name="LeoPRT")
        s1._add_machine_row(code=MACHINE_MFP, note="Leo MFP (DMT EU/NL)", model_name="LeoMFP")
        s1._reindex_machine_stt()
        s1.sync_state_from_ui()
        s4.refresh_kanban_board()

    # 1. Visual Rule Builder first (so it saves Leo tree snapshot into SANDBOX_DB before g04!)
    fm = BOMFilterManager(base_dir=SANDBOX, remote_db_path=SANDBOX_DB)
    raw_prt_copy = INPUTS / MACHINE_PRT / "PLM_T10C213NL1_raw.xlsx"
    vb = BOMVisualRuleBuilderDialog(
        filter_manager=fm,
        initial_model=MODEL_PROJECT,
        initial_file=raw_prt_copy,
        parent=win,
    )
    # Clamp all large dialog sizes inside desktop workarea (~1360x740)
    vb.resize(1320, 725)
    vb.show()
    wait_ms(600)
    metrics["leo_bolocbom_rules"] = len(fm.get_rules_for_model(MODEL_PROJECT))
    shot(vb, "g34_visual_builder_edit_tree.png", resize=False)
    vb.close()

    # 2. BOMFilterConfigDialog (g04) - now Leo has the tree badge!
    bf = BOMFilterConfigDialog(filter_manager=fm, initial_model=MODEL_PROJECT, parent=win)
    bf.resize(1220, 725)
    bf.show()
    wait_ms(450)
    shot(bf, "g04_filter_config.png", resize=False)
    bf.close()

    # 3. StandaloneBOMFilterDialog (g06, g07) on a sandbox copy of PLM_T10C213NL1_raw.xlsx
    if FILTER_DEMO_DIR.exists():
        shutil.rmtree(FILTER_DEMO_DIR)
    FILTER_DEMO_DIR.mkdir(parents=True)
    flt_target = FILTER_DEMO_DIR / f"PLM_{MACHINE_PRT}.xlsx"
    shutil.copy2(raw_prt_copy, flt_target)
    rows_before = count_excel_data_rows(flt_target)
    st_dlg = StandaloneBOMFilterDialog(
        initial_model=MODEL_PROJECT,
        initial_path=flt_target,
        filter_manager=fm,
        parent=win,
    )
    st_dlg.resize(1120, 725)
    shot(st_dlg, "g06_standalone_before.png", resize=False)
    st_dlg.btn_start.click()
    wait_until(lambda: st_dlg.worker is None or not st_dlg.worker.isRunning(), timeout_s=120.0)
    wait_ms(600)
    shot(st_dlg, "g07_standalone_after.png", resize=False)
    rows_after = count_excel_data_rows(flt_target)
    metrics["standalone_filter"] = {
        "rows_before": rows_before,
        "rows_after": rows_after,
        "rows_pruned": rows_before - rows_after,
        "backup_files": [p.name for p in sorted(FILTER_DEMO_DIR.glob("**/*.xls*"))],
    }
    st_dlg.close()

    # 4. PLMDownloadDialog (g01, g02) & BOMScanDialog (g03)
    plm_dlg = PLMDownloadDialog(
        parent=win,
        default_dir=RUN_DIR / MODEL_PROJECT,
        initial_model=MODEL_PROJECT,
        config_path=SANDBOX_CFG,
        project_parts=[MACHINE_PRT, MACHINE_MFP],
    )
    plm_dlg.resize(1180, 725)
    plm_dlg.show()
    wait_ms(400)
    plm_dlg.tab_config.setCurrentIndex(0)
    wait_ms(250)
    shot(plm_dlg, "g01_plm_download_tc24.png", resize=False)
    plm_dlg.tab_config.setCurrentIndex(1)
    wait_ms(250)
    shot(plm_dlg, "g02_plm_download_sap.png", resize=False)
    plm_dlg.close()

    scan_dlg = BOMScanDialog(
        parent=win,
        dest_dir=RUN_DIR / MODEL_PROJECT,
        project_parts=[MACHINE_PRT, MACHINE_MFP],
        config_path=SANDBOX_CFG,
    )
    scan_dlg.resize(1120, 720)
    shot(scan_dlg, "g03_bom_scan.png", resize=False)
    scan_dlg.close()

    # 5. Prepare isolated UPDATE_DEMO_DIR from E2E 13/11 BOM + newer 19/11 PLM & R3, then run REAL Excel COM BOMUpdateDialog
    if UPDATE_DEMO_DIR.exists():
        shutil.rmtree(UPDATE_DEMO_DIR)
    UPDATE_DEMO_DIR.mkdir(parents=True)
    bom_upd_target = UPDATE_DEMO_DIR / f"BOM_{MACHINE_PRT}.xlsm"
    shutil.copy2(dir_prt / f"BOM_{MACHINE_PRT}.xlsm", bom_upd_target)
    if (dir_prt / "capnhat" / "old").exists():
        shutil.copytree(dir_prt / "capnhat" / "old", UPDATE_DEMO_DIR / "capnhat" / "old")
    if (dir_prt / "phutrach").exists():
        shutil.copytree(dir_prt / "phutrach", UPDATE_DEMO_DIR / "phutrach")
    plm_1911_dst = UPDATE_DEMO_DIR / "PLM_T10C213NL1.xlsx"
    r3_1911_dst = UPDATE_DEMO_DIR / "R3_T10C213NL1_19_11_2026.xls"
    shutil.copy2(INPUTS / MACHINE_PRT / "PLM_T10C213NL1_1911.xlsx", plm_1911_dst)
    shutil.copy2(INPUTS / MACHINE_PRT / "R3_T10C213NL1_19_11_2026.xls", r3_1911_dst)

    metrics["bom_before_update"] = bom_report(bom_upd_target)
    upd_dlg = BOMUpdateDialog(parent=win, initial_dir=UPDATE_DEMO_DIR)
    upd_dlg.resize(1040, 725)
    upd_dlg.show()
    wait_ms(450)
    shot(upd_dlg, "g08_update_dialog_scanned.png", resize=False)

    n_log_upd = len(LOG_ENTRIES)
    t_u0 = time.time()
    upd_dlg._start_update(True, True)
    wait_until(lambda: upd_dlg._worker is None or not upd_dlg._worker.isRunning(), timeout_s=420.0, poll_ms=500)
    upd_elapsed = round(time.time() - t_u0, 1)
    wait_ms(700)
    sb = upd_dlg.txt_log.verticalScrollBar()
    sb.setValue(sb.maximum())
    shot(upd_dlg, "g09_update_dialog_done.png", resize=False)
    metrics["bom_update_elapsed_sec"] = upd_elapsed
    metrics["bom_update_log_tail"] = upd_dlg.txt_log.toPlainText().splitlines()[-15:]
    metrics["bom_after_update"] = bom_report(bom_upd_target)
    upd_dlg.close()

    upd_msgs = [e for e in LOG_ENTRIES[n_log_upd:] if "Hoàn" in e[1] or "Update" in e[1] or e[0] == "info"]
    if upd_msgs:
        render_msg_box(upd_msgs[-1][1], upd_msgs[-1][2], "g10_msg_update_done.png")
        metrics["bom_update_msg"] = upd_msgs[-1][2]

    # Inject Rev_List 15-col sheet into UPDATE_DEMO_DIR BOM_<Code>.xlsm BEFORE discrepancy filter / Excel Views
    rev_inject_res = inject_rev_list_sheet_into_bom(
        bom_path=bom_upd_target,
        rev_list_path=rev_file,
        rev_mode="main",
        filter_by_machine=True,
    )
    metrics["rev_list_inject"] = {
        "success": getattr(rev_inject_res, "success", True),
        "sheet_name": getattr(rev_inject_res, "sheet_name", "Rev_List"),
        "row_count": getattr(rev_inject_res, "row_count", None),
        "ok_count": getattr(rev_inject_res, "ok_count", None),
        "ng_count": getattr(rev_inject_res, "ng_count", None),
        "missing_r3_count": getattr(rev_inject_res, "missing_r3_count", None),
        "message": getattr(rev_inject_res, "message", ""),
    }

    # Now capture CTTT_Total Quick View (g32, g33) & RevListCompareDialog (g35) on the live updated BOM_T10C213NL1.xlsm
    qv = CtttTotalQuickViewDialog(
        bom_path=bom_upd_target,
        machine_bom_map={
            MACHINE_PRT: bom_upd_target,
            MACHINE_MFP: dir_mfp / f"BOM_{MACHINE_MFP}.xlsm",
        },
        initial_machine=MACHINE_PRT,
        parent=win,
    )
    qv.resize(1320, 725)
    qv.show()
    wait_until(lambda: qv._worker is None or not qv._worker.isRunning(), timeout_s=60.0)
    wait_ms(500)
    if getattr(qv, "report", None) is not None:
        rep = qv.report
        ok_cnt = sum(1 for r in rep.rows if str(r.overall_check).upper() == "OK")
        ng_cnt = sum(1 for r in rep.rows if str(r.overall_check).upper() != "OK")
        metrics["quick_view_report"] = {
            "total_parts": len(rep.rows),
            "ok_count": ok_cnt,
            "ng_count": ng_cnt,
            "member_count": len(rep.member_summaries),
            "kpi": dict(getattr(rep, "kpi", {}) or {}),
        }
        print(f"[quickview] total={len(rep.rows)}, ok={ok_cnt}, ng={ng_cnt}", flush=True)
        if ok_cnt <= 500:
            raise AssertionError(f"Expected ok_count > 500 from real Leo PLM+R3 match, got {ok_cnt}")
    # Stage 1 visual Col K note in Tab 1 so screenshot shows highlight + Lưu Cột K (1) without mutating file
    if qv.parts_table.rowCount() > 0:
        it_k = qv.parts_table.item(0, 11)
        if it_k is not None:
            it_k.setText("Kiểm tra chênh lệch SL thực tế với R3/PLM")
            wait_ms(200)
    shot(qv, "g32_cttt_quick_view_parts.png", resize=False)
    qv.main_tabs.setCurrentIndex(1)
    wait_ms(400)
    shot(qv, "g33_cttt_quick_view_members.png", resize=False)
    if getattr(qv, "_pending_col_k_edits", None):
        qv._on_discard_col_k_clicked()
    qv.close()

    rl_dlg = RevListCompareDialog(
        bom_path=bom_upd_target,
        rev_list_path=rev_file,
        machine_bom_map={
            MACHINE_PRT: bom_upd_target,
            MACHINE_MFP: dir_mfp / f"BOM_{MACHINE_MFP}.xlsm",
        },
        initial_machine=MACHINE_PRT,
        parent=win,
    )
    rl_dlg.resize(1320, 725)
    rl_dlg.show()
    wait_until(lambda: rl_dlg._load_worker is None or not rl_dlg._load_worker.isRunning(), timeout_s=60.0)
    wait_ms(500)
    if getattr(rl_dlg, "report", None) is not None:
        rr = rl_dlg.report
        metrics["rev_compare_dialog"] = {
            "matched_col": rr.matched_machine_col,
            "total_rows": len(rr.rows),
            "version": rr.rev_list_meta.version,
            "issued_date": rr.rev_list_meta.issued_date,
        }
    shot(rl_dlg, "g35_rev_list_compare.png", resize=False)
    rl_dlg.close()

    # Now run Step 4 Discrepancy Filter (NG/#N/A to Col K) on the updated BOM_T10C213NL1.xlsm
    # Temporarily point s4 active machine context to bom_upd_target via monkeypatched _get_active_machine_context
    orig_ctx = s4._get_active_machine_context
    s4._get_active_machine_context = lambda create_dir=False: (
        MACHINE_PRT,
        None,
        MODEL_PROJECT,
        UPDATE_DEMO_DIR,
        bom_upd_target,
    )
    n_log_flt = len(LOG_ENTRIES)
    try:
        s4._on_filter_discrepancies_clicked()
    finally:
        s4._get_active_machine_context = orig_ctx
    flt_msgs = LOG_ENTRIES[n_log_flt:]
    if flt_msgs:
        if "ERR_EXCEL" in flt_msgs[-1][2]:
            raise RuntimeError(f"Discrepancy filter failed: {flt_msgs[-1][2]}")
        render_msg_box(flt_msgs[-1][1], flt_msgs[-1][2], "g11_msg_filter_done.png")
        metrics["discrepancy_filter_msg"] = flt_msgs[-1][2]
    metrics["bom_after_filter"] = bom_report(bom_upd_target)

    # 6. MemberRosterDialog (g15) with Leo filter + staged amber edit
    mdb = MemberDatabaseManager(base_dir=SANDBOX, remote_db_path=SANDBOX_DB)
    roster_dlg = MemberRosterDialog(parent=win, base_dir=SANDBOX, remote_db_path=SANDBOX_DB)
    roster_dlg.resize(1300, 725)
    roster_dlg.show()
    wait_ms(400)
    if hasattr(roster_dlg, "combo_model_filter"):
        idx_l = roster_dlg.combo_model_filter.findText(MODEL_PROJECT, Qt.MatchFlag.MatchContains)
        if idx_l >= 0:
            roster_dlg.combo_model_filter.setCurrentIndex(idx_l)
            wait_ms(250)
    # Find first visible row and stage one harmless UI-only note edit (col 7) so amber highlight + (1) show cleanly
    for vis_r in range(roster_dlg.member_table.rowCount()):
        if not roster_dlg.member_table.isRowHidden(vis_r):
            roster_dlg.member_table.selectRow(vis_r)
            wait_ms(200)
            it_note = roster_dlg.member_table.item(vis_r, 7)
            if it_note is not None:
                it_note.setText("Phụ trách DMT LeoPRT / LeoMFP")
                wait_ms(200)
            break
    shot(roster_dlg, "g15_roster.png", resize=False)
    roster_dlg.close()

    # 7. ModelMachineManagerDialog (g16)
    s1._open_model_machine_manager_dialog_ref = True
    DIALOG_QUEUE[:] = [
        ("g16_model_manager.png", lambda d: d.combo_model.setCurrentText("Leo PRT") if hasattr(d, "combo_model") else None)
    ]
    s1._open_model_machine_manager_dialog()
    DIALOG_QUEUE.clear()

    # 8. PCDPlanScanDialog (g17)
    pcd_dlg = PCDPlanScanDialog(parent=win)
    pcd_dlg.resize(1120, 725)
    shot(pcd_dlg, "g17_pcd_scan.png", resize=False)
    pcd_dlg.close()

    # 9. ResumeProjectDialog (g36) scanning RUN_DIR (uncheck hide_junk so sample_data/sandbox entries show)
    res_dlg = ResumeProjectDialog(base_dir=RUN_DIR, settings_path=SANDBOX_CFG, parent=win)
    res_dlg.resize(1180, 720)
    res_dlg.show()
    wait_ms(300)
    if hasattr(res_dlg, "chk_hide_junk"):
        res_dlg.chk_hide_junk.setChecked(False)
        wait_ms(350)
    shot(res_dlg, "g36_resume_project.png", resize=False)
    res_dlg.close()

    # 10. BomSourceUndoDialog (g37) previewing RUN_DIR/Leo/T10C213NL1 & T10C2D3NL1
    undo_targets = [
        (dir_prt, MACHINE_PRT, MODEL_PROJECT),
        (dir_mfp, MACHINE_MFP, MODEL_PROJECT),
    ]
    undo_dlg = BomSourceUndoDialog(
        initial_targets=undo_targets,
        source_label="Dự án Leo DMT (2 máy đã chọn trên Kanban)",
        default_browse_dir=RUN_DIR / MODEL_PROJECT,
        parent=win,
    )
    undo_dlg.resize(1120, 720)
    shot(undo_dlg, "g37_bom_undo_preview.png", resize=False)
    undo_dlg.close()

    # 11. Email Previews (g18 assign, g19 manager) — NEVER send
    DIALOG_QUEUE[:] = [("g18_mail_assign.png", None)]
    s1._on_send_assignment_email()
    DIALOG_QUEUE[:] = [("g19_mail_manager.png", None)]
    s4._on_send_management_review_email()
    DIALOG_QUEUE.clear()

    save_metrics(metrics)
    return metrics


# ---------------------------------------------------------------------------
# Part 3: Excel COM Views (ReadOnly=True on sandbox BOM_T10C213NL1.xlsm)
# ---------------------------------------------------------------------------

def run_part_excel() -> dict[str, Any]:
    import openpyxl
    import pythoncom
    import win32com.client

    metrics = load_metrics()
    bom_path = UPDATE_DEMO_DIR / f"BOM_{MACHINE_PRT}.xlsm"
    if not bom_path.exists():
        raise FileNotFoundError(f"Expected updated sandbox BOM at {bom_path}")

    # Copy BOM_T10C213NL1.xlsm to a clean local viewer copy to inspect non-hidden Rev_List vs filtered sheets
    pythoncom.CoInitialize()
    xl = win32com.client.DispatchEx("Excel.Application")
    xl.AutomationSecurity = 3
    xl.DisplayAlerts = False
    xl.Visible = False
    wb = None
    try:
        wb = xl.Workbooks.Open(str(bom_path), UpdateLinks=0, ReadOnly=True)
        jobs = [
            ("CTTT", "Q", 22, "g12_excel_cttt.png"),
            ("PLM", "P", 22, "g13_excel_plm.png"),
            ("CTTT_Total", "K", 22, "g14_excel_cttt_total.png"),
            ("Rev_List", "O", 26, "g39_excel_rev_list.png"),
        ]
        # Force recalc on read-only copy in memory so Rev_List INDEX/MATCH & CTTT_Total show values cleanly
        xl.CalculateFull()
        time.sleep(0.5)
        for sheet_name, end_col, target_vis, out_name in jobs:
            ws = wb.Worksheets(sheet_name)
            ws.Activate()
            used_last = min(max(ws.UsedRange.Row + ws.UsedRange.Rows.Count - 1, 35), 950)
            vis_col = "C" if sheet_name in ("CTTT", "PLM") else "A"
            vis_rows: list[int] = []
            try:
                vis_areas = ws.Range(f"{vis_col}1:{vis_col}{used_last}").SpecialCells(12).Areas
                for area in vis_areas:
                    r0 = int(area.Row)
                    rc = int(area.Rows.Count)
                    for r in range(r0, r0 + rc):
                        vis_rows.append(r)
                        if len(vis_rows) >= target_vis:
                            break
                    if len(vis_rows) >= target_vis:
                        break
            except Exception:
                vis_rows = list(range(1, min(used_last, 35) + 1))
            end_row = vis_rows[-1] if vis_rows else 35
            addr = f"A1:{end_col}{end_row}"
            rng = ws.Range(addr)
            out_file = assert_safe_local_path(OUT_IMAGES / out_name)
            for attempt in range(4):
                co = None
                try:
                    rng.CopyPicture(1, 2)  # xlScreen, xlBitmap
                    time.sleep(0.25)
                    co = ws.ChartObjects().Add(0, 0, rng.Width, rng.Height)
                    co.Activate()
                    co.Chart.Paste()
                    co.Chart.Export(str(out_file))
                    co.Delete()
                    co = None
                    break
                except Exception:
                    if co is not None:
                        try:
                            co.Delete()
                        except Exception:
                            pass
                    if attempt == 3:
                        raise
                    time.sleep(0.5)
            sz = out_file.stat().st_size
            print(f"[excel] {sheet_name:12s} {addr:10s} (vis={len(vis_rows)}) -> {out_name} ({sz:,} bytes)", flush=True)
            if sz <= 20_000:
                raise RuntimeError(f"Exported Excel image {out_name} looks blank ({sz} bytes)")
        metrics["excel_views_captured"] = [j[3] for j in jobs]
    finally:
        if wb is not None:
            try:
                wb.Close(False)
            except Exception:
                pass
        try:
            xl.Quit()
        except Exception:
            pass
        pythoncom.CoUninitialize()

    save_metrics(metrics)
    return metrics


# ---------------------------------------------------------------------------
# Part 4: Settings Tabs, Delta Update Dialog, and JA/ZH Showcases (v1.2.5)
# ---------------------------------------------------------------------------

def run_part_extra(win: Any) -> dict[str, Any]:
    from src.gui.settings_dialog import SettingsDialog
    from src.gui.styles import get_theme_manager
    from src.gui.update_dialog import UpdateDialog
    from src.services.app_updates import AppUpdateManager
    from src.services.update_delivery import UpdateCandidate, UpdateDeliveryService
    from src.ui.i18n import get_i18n

    metrics = load_metrics()
    get_theme_manager().set_theme("light", apply_stylesheet=True)
    get_i18n().set_language("vi")

    # 1. Settings 5 tabs (g20..g24)
    sd = SettingsDialog(parent=win, config_path=SANDBOX_CFG)
    sd.resize(1040, 710)
    sd.show()
    wait_ms(350)
    for idx, fname in enumerate([
        "g20_settings_tc24.png",
        "g21_settings_sap.png",
        "g22_settings_paths.png",
        "g23_settings_theme.png",
        "g24_settings_email.png",
    ]):
        sd.tab_widget.setCurrentIndex(idx)
        wait_ms(250)
        shot(sd, fname, resize=False)
    sd.close()

    # 2. Delta Update Dialog (g27) mocking v1.2.4 -> v1.2.5 with real delta size
    rel_notes = json.loads((ROOT / "release.json").read_text(encoding="utf-8"))["notes"]
    delta_bytes = 4798777
    local_delta = ROOT / "release_artifacts" / "SSBOM_Manager-1.2.4_to_1.2.5.mpdelta"
    if local_delta.is_file():
        delta_bytes = local_delta.stat().st_size
    cand = UpdateCandidate(
        version="1.2.5",
        package_name="SSBOM_Manager-1.2.4_to_1.2.5.mpdelta",
        source_location="LAN: release_update\\SSBOM_Manager-1.2.4_to_1.2.5.mpdelta",
        package_sha256="e3b0c44298fc1c149afbf4c8996fb92427ae41e4649b934ca495991b7852b855",
        package_size=delta_bytes,
        is_delta=True,
        base_version="1.2.4",
        changed_files=18,
        release_notes=rel_notes,
    )
    delivery = UpdateDeliveryService(base_dir=SANDBOX, current_version="1.2.4")
    mgr = AppUpdateManager(install_root=SANDBOX)
    ud = UpdateDialog(
        parent=win,
        candidate=cand,
        current_version="1.2.4",
        delivery_service=delivery,
        update_manager=mgr,
    )
    ud.resize(780, 620)
    shot(ud, "g27_software_update.png", resize=False)
    ud.close()
    metrics["delta_124_to_125_bytes"] = delta_bytes

    # 3. JA & ZH live i18n screenshots on Step 4 Kanban (g28, g29) & Settings (g30, g31)
    # Bind Leo DMT project workspace so JA/ZH Kanban show real T10C213NL1 / T10C2D3NL1 instead of sample 1102YJ3NL0
    from PyQt6.QtWidgets import QCheckBox
    leader = win.leader_view
    s1 = leader.step1_widget
    s4 = leader.step4_widget
    win.tabs.setCurrentIndex(0)
    leader.switch_to_step(0)
    s1.edit_base_dir.setText(str(RUN_DIR))
    s1.state.base_dir = RUN_DIR
    if s1.model_combo.findText(MODEL_PROJECT) >= 0:
        s1.model_combo.setCurrentText(MODEL_PROJECT)
    else:
        s1.model_combo.setEditText(MODEL_PROJECT)
    if s1.stage_combo.count() >= 3:
        s1.stage_combo.setCurrentIndex(2)
    s1.machine_table.setRowCount(0)
    s1._add_machine_row(code=MACHINE_PRT, note="Leo PRT (DMT EU/NL)", model_name="LeoPRT")
    s1._add_machine_row(code=MACHINE_MFP, note="Leo MFP (DMT EU/NL)", model_name="LeoMFP")
    s1._reindex_machine_stt()
    wanted_set = {f.stem for f in sorted((INPUTS / MACHINE_PRT / "phutrach").glob("*.xlsm"))} | {
        f.stem for f in sorted((INPUTS / MACHINE_MFP / "phutrach").glob("*.xlsm"))
    }
    s1._set_all_staff_checked(False)
    for r, a in enumerate(s1.state.staff_roster):
        if a.engineer_name in wanted_set:
            chk_w = s1.staff_table.cellWidget(r, 0)
            if chk_w:
                chk = chk_w.findChild(QCheckBox)
                if chk:
                    chk.setChecked(True)
    s1.chk_only_assigned_model.setChecked(True)
    s1._filter_staff_table()
    s1.sync_state_from_ui()
    leader.switch_to_step(3)
    s4.refresh_kanban_board()
    leader.refresh_kpi_cards()
    idx_prt = s4.combo_active_machine.findText(MACHINE_PRT)
    if idx_prt >= 0:
        s4.combo_active_machine.setCurrentIndex(idx_prt)
    for lang, main_img, cfg_img in (
        ("ja", "g28_i18n_ja.png", "g30_settings_ja.png"),
        ("zh", "g29_i18n_zh.png", "g31_settings_zh.png"),
    ):
        get_i18n().set_language(lang)
        s4.refresh_kanban_board()
        leader.refresh_kpi_cards()
        wait_ms(450)
        shot(win, main_img)
        sd_lang = SettingsDialog(parent=win, config_path=SANDBOX_CFG)
        sd_lang.resize(1040, 710)
        sd_lang.tab_widget.setCurrentIndex(3)
        shot(sd_lang, cfg_img, resize=False)
        sd_lang.close()

    # Restore VI + Light before exit
    get_i18n().set_language("vi")
    get_theme_manager().set_theme("light", apply_stylesheet=True)
    save_metrics(metrics)
    return metrics


def main() -> None:
    parser = argparse.ArgumentParser(description="Capture Leo DMT screenshots & metrics in isolated sandbox.")
    parser.add_argument("part", nargs="?", default="all", choices=["prep", "e2e", "tools", "excel", "extra", "all"])
    args = parser.parse_args()

    repo_cfg_backup = REPO_CFG.read_bytes() if REPO_CFG.exists() else None
    try:
        prepare_sandbox_inputs(force_recopy=(args.part == "prep"))
        if args.part == "prep":
            print("[OK] Sandbox prepared:", SANDBOX, flush=True)
            return

        if args.part == "excel":
            run_part_excel()
            print("[DONE] Metrics saved to:", METRICS_PATH, flush=True)
            return

        os.chdir(SANDBOX)
        from PyQt6.QtWidgets import QApplication
        from src.gui.app import SSBOMMainWindow
        from src.ui.i18n import get_i18n

        patch_module_defaults()
        app = QApplication.instance() or QApplication(sys.argv)
        install_gui_patches()
        get_i18n().set_language("vi")

        win = SSBOMMainWindow(base_dir=SANDBOX, config_path=SANDBOX_CFG)
        # Prevent background startup update checks / popups during scripted capture
        for attr in ("_periodic_update_timer",):
            t_obj = getattr(win, attr, None)
            if t_obj is not None:
                t_obj.stop()
        if getattr(win, "_update_check_worker", None) is not None:
            try:
                win._update_check_worker.quit()
            except Exception:
                pass

        win.resize(1360, 740)
        win.show()
        wait_ms(400)

        if args.part in ("e2e", "all"):
            run_part_e2e(win)
        if args.part in ("tools", "all"):
            run_part_tools(win)
        if args.part in ("excel", "all"):
            run_part_excel()
        if args.part in ("extra", "all"):
            run_part_extra(win)

        # Remove orphan unused g05_visual_builder.png if present
        orphan = OUT_IMAGES / "g05_visual_builder.png"
        if orphan.exists():
            assert_safe_local_path(orphan)
            orphan.unlink()
            print("[cleanup] Deleted obsolete docs/images/g05_visual_builder.png")

        win.close()
        app.processEvents()
        app.quit()
        print("[DONE] Metrics saved to:", METRICS_PATH, flush=True)
    finally:
        if repo_cfg_backup is not None and REPO_CFG.read_bytes() != repo_cfg_backup:
            REPO_CFG.write_bytes(repo_cfg_backup)
            print("[safety] Restored repo config/settings.json")


if __name__ == "__main__":
    main()
    sys.stdout.flush()
    sys.stderr.flush()
    sys.exit(0)
