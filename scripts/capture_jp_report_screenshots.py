"""Capture fresh v1.1.4 Light-Mode screenshots in both Vietnamese (vi) and Japanese (ja)
for the 1-slide Japanese-standard corporate report decks (Model: Iris2024, Machine: 110C3M3AK0).
"""

from __future__ import annotations

import json
import os
import shutil
import sys
import warnings
from pathlib import Path

warnings.filterwarnings("ignore")
ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))
os.environ["QT_QPA_PLATFORM"] = "windows"
os.environ.setdefault("SSBOM_DISABLE_EXCEL_COM", "1")

from PyQt6.QtCore import QEventLoop, QTimer
from PyQt6.QtWidgets import QApplication, QCheckBox, QMessageBox

RUN_DIR = ROOT / "sample_data" / "run"
OUT_DIR = ROOT / "docs" / "images" / "report_v114"
CFG_PATH = ROOT / "config" / "settings.json"
MACHINE = "110C3M3AK0"
MODEL = "Iris2024"
W, H = 1520, 920

# Actual Cơ 1.2 members assigned to Iris 2024 in MemberDatabaseManager
IRIS2024_MEMBERS = {
    "Chien_mecha1.2",
    "Duong_mecha1.2",
    "Hai_mecha1.2",
    "Ly_mecha1.2",
    "Nhung_mecha1.2",
    "Thai_mecha1.2",
    "Thuong_mecha1.2",
    "Tu_mecha1.2",
    "VietE_mecha1.2",
}


def ensure_iris2024_run_dir() -> Path:
    """Ensure sample_data/run/Iris2024/110C3M3AK0 exists with model_name='Iris2024'."""
    old_virgo_dir = RUN_DIR / "Virgo"
    iris_dir = RUN_DIR / MODEL
    if old_virgo_dir.exists() and not iris_dir.exists():
        shutil.move(str(old_virgo_dir), str(iris_dir))
    elif old_virgo_dir.exists() and iris_dir.exists():
        shutil.rmtree(str(old_virgo_dir), ignore_errors=True)

    mdir = iris_dir / MACHINE
    mdir.mkdir(parents=True, exist_ok=True)
    proj_json = mdir / ".ssbom_project.json"
    proj_data = {
        "model_name": MODEL,
        "machine_code": MACHINE,
        "stage": "ma1",
        "last_active_step": 3,
        "updated_at": "2026-11-02T12:55:00",
    }
    proj_json.write_text(json.dumps(proj_data, indent=2, ensure_ascii=False), encoding="utf-8")

    # Ensure phutrach folder has files matching IRIS2024_MEMBERS so scan_submissions sees 9/9 OK
    phutrach_dir = mdir / "phutrach"
    if phutrach_dir.exists():
        hung_old = phutrach_dir / "Hung_mecha1.1.xlsm"
        hai_new = phutrach_dir / "Hai_mecha1.2.xlsm"
        if hung_old.exists() and not hai_new.exists():
            shutil.move(str(hung_old), str(hai_new))
    return mdir


def wait(ms: int = 350) -> None:
    loop = QEventLoop()
    QTimer.singleShot(ms, loop.quit)
    loop.exec()
    for _ in range(4):
        QApplication.processEvents()


def shot(widget, name: str, w: int = W, h: int = H, resize: bool = True) -> None:
    if resize:
        widget.resize(w, h)
    widget.show()
    wait(400)
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    pm = widget.grab()
    pm.save(str(OUT_DIR / name), "PNG")
    print(f"[shot] {name} ({pm.width()}x{pm.height()})", flush=True)


def capture_for_lang(app: QApplication, lang: str, mdir: Path) -> None:
    import src.gui.plm_download_dialog as plm_mod
    from src.gui.app import SSBOMMainWindow
    from src.gui.styles import get_theme_manager
    from src.ui.i18n import get_i18n, save_language_preference

    plm_mod.get_persisted_download_dir = lambda *a, **k: mdir

    save_language_preference(lang)
    get_i18n().set_language(lang)
    get_theme_manager().set_theme("light", apply_stylesheet=True)

    QMessageBox.information = staticmethod(lambda *a, **k: QMessageBox.StandardButton.Ok)
    QMessageBox.warning = staticmethod(lambda *a, **k: QMessageBox.StandardButton.Ok)
    QMessageBox.critical = staticmethod(lambda *a, **k: QMessageBox.StandardButton.Ok)
    QMessageBox.question = staticmethod(lambda *a, **k: QMessageBox.StandardButton.Yes)

    win = SSBOMMainWindow()
    get_i18n().set_language(lang)
    win.resize(W, H)
    win.show()
    wait(300)

    leader = win.leader_view
    s1, s3 = leader.step1_widget, leader.step3_widget

    win.tabs.setCurrentIndex(0)
    leader.switch_to_step(0)
    s1.edit_base_dir.setText(str(RUN_DIR))
    s1.state.base_dir = RUN_DIR
    if s1.model_combo.findText(MODEL) < 0:
        s1.model_combo.addItem(MODEL)
    s1.model_combo.setCurrentText(MODEL)
    s1.stage_combo.setCurrentIndex(0)
    s1.machine_table.setRowCount(0)
    s1._add_machine_row(code=MACHINE, model_name=MODEL)
    s1._reindex_machine_stt()
    s1._set_all_staff_checked(False)
    for r, a in enumerate(s1.state.staff_roster):
        if a.engineer_name in IRIS2024_MEMBERS:
            chk = s1.staff_table.cellWidget(r, 0).findChild(QCheckBox)
            if chk:
                chk.setChecked(True)
    s1.chk_only_assigned_model.setChecked(True)
    s1._filter_staff_table()
    s1.sync_state_from_ui()
    for m in s1.state.machines:
        if m.machine_code == MACHINE:
            m.folder_path = mdir
            m.plm_file = mdir / f"PLM_{MACHINE}.xlsx"
            m.r3_file = mdir / f"R3_{MACHINE}.xlsx"
    s3.scan_submissions()
    leader.refresh_kpi_cards()
    if hasattr(s1, "_check_and_show_resume_banner"):
        s1._check_and_show_resume_banner()
    shot(win, f"{lang}_s1_leader.png")
    win.close()


def main() -> None:
    cfg_backup = CFG_PATH.read_bytes() if CFG_PATH.exists() else None
    mdir = ensure_iris2024_run_dir()
    app = QApplication.instance() or QApplication(sys.argv)
    try:
        capture_for_lang(app, "vi", mdir)
        capture_for_lang(app, "ja", mdir)
    finally:
        if cfg_backup is not None:
            CFG_PATH.write_bytes(cfg_backup)


if __name__ == "__main__":
    main()
    os._exit(0)
