"""Regression unit tests for UI/UX layout, responsive geometry, Dark Mode, and i18n WeakMethod fixes."""

from __future__ import annotations

import gc
import json
import re
import weakref
from pathlib import Path

import pytest
from PyQt6.QtWidgets import QApplication, QDialog, QPushButton, QWidget

from src.gui.bom_update_dialog import BOMUpdateDialog
from src.gui.leader_view import Step4ComparisonReportingWidget, WizardStepHeader, LeaderSessionState
from src.gui.member_roster_dialog import MemberRosterDialog
from src.gui.member_view import MemberWorkflowStepper, MemberWorkspaceView
from src.gui.styles import ensure_window_fits_screen, get_theme_manager
from src.gui.styles.screen_utils import ScreenMetrics, compute_smart_geometry
from src.ui.i18n import I18nManager, get_i18n

PROJECT_ROOT = Path(__file__).resolve().parent.parent.parent
LOCALES_DIR = PROJECT_ROOT / "locales"


def test_bom_update_dialog_pick_buttons_do_not_overlap(qapp, tmp_path: Path):
    """Verify btn_pick_bom, btn_pick_plm, btn_pick_r3 in BOMUpdateDialog have distinct Y coordinates and do not overlap."""
    dlg = BOMUpdateDialog(initial_dir=tmp_path)
    dlg.show()
    qapp.processEvents()

    for btn in (dlg.btn_pick_bom, dlg.btn_pick_plm, dlg.btn_pick_r3):
        assert btn.height() <= 28
        assert "min-height: 0px" in btn.styleSheet()

    # Map each button's top-left Y to the status_box coordinate space
    y_bom = dlg.btn_pick_bom.mapTo(dlg.status_box, dlg.btn_pick_bom.rect().topLeft()).y()
    h_bom = dlg.btn_pick_bom.height()
    y_plm = dlg.btn_pick_plm.mapTo(dlg.status_box, dlg.btn_pick_plm.rect().topLeft()).y()
    h_plm = dlg.btn_pick_plm.height()
    y_r3 = dlg.btn_pick_r3.mapTo(dlg.status_box, dlg.btn_pick_r3.rect().topLeft()).y()

    assert y_plm >= y_bom + h_bom, f"btn_pick_plm (y={y_plm}) overlaps btn_pick_bom (bottom={y_bom + h_bom})"
    assert y_r3 >= y_plm + h_plm, f"btn_pick_r3 (y={y_r3}) overlaps btn_pick_plm (bottom={y_plm + h_plm})"
    dlg.close()


def test_compute_smart_geometry_clamps_minimums_on_small_screens(qapp, monkeypatch):
    """Verify compute_smart_geometry clamps min_w and min_h when screen is smaller than requested minimums."""
    w = QWidget()
    small_metrics = ScreenMetrics(
        screen_w=1024,
        screen_h=768,
        avail_x=0,
        avail_y=0,
        avail_w=1024,
        avail_h=680,
        device_pixel_ratio=1.25,
        dpi=120.0,
        is_compact=True,
        is_ultra_compact=True,
    )
    monkeypatch.setattr("src.gui.styles.screen_utils.get_screen_metrics", lambda *_: small_metrics)
    _x, _y, target_w, target_h, is_compact = compute_smart_geometry(
        w,
        ideal_w=1100,
        ideal_h=760,
        min_w=980,
        min_h=650,
        max_w_ratio=0.92,
        max_h_ratio=0.85,
        margin_bottom=24,
    )
    assert is_compact is True
    assert target_h <= small_metrics.avail_h - 24
    assert target_w <= small_metrics.avail_w


def test_ensure_window_fits_screen_lowers_excessive_minimum_height(qapp):
    """Verify ensure_window_fits_screen lowers minimumHeight if a widget has minimumHeight > available screen height."""
    w = QDialog()
    w.setMinimumSize(600, 5000)
    w.resize(600, 5000)
    ensure_window_fits_screen(w, margin_bottom=24)
    assert w.minimumHeight() < 5000
    assert w.height() <= w.minimumHeight() or w.height() < 5000


def test_i18n_weakmethod_allows_dialog_garbage_collection():
    """Verify subscribing a dialog's bound method to I18nManager does not leak the dialog after closure."""
    mgr = I18nManager()

    class DummyDialog:
        def __init__(self):
            self.calls = 0

        def retranslate_ui(self, _lang: str | None = None):
            self.calls += 1

    dlg = DummyDialog()
    ref = weakref.ref(dlg)
    mgr.subscribe(dlg.retranslate_ui)
    assert dlg.retranslate_ui in mgr._listeners

    mgr.set_language("ja")
    assert dlg.calls == 1

    # Delete dialog reference and trigger GC
    del dlg
    gc.collect()
    assert ref() is None, "DummyDialog was leaked by I18nManager._listeners"

    # Switching language after dialog GC must prune the dead WeakMethod cleanly
    mgr.set_language("zh")
    assert len(mgr._listeners) == 0


def test_icon_bearing_buttons_have_no_duplicate_leading_emoji():
    """Verify translation keys for buttons that already attach vector QIcons do not start with a duplicate emoji."""
    icon_button_keys = [
        "app.action.send_error_log",
        "app.status.btn_log",
        "bom_update.btn_open_archive",
        "bom_update.btn_open_target",
        "bom_update.btn_run_both",
        "bom_update.btn_run_plm",
        "bom_update.btn_run_r3",
        "leader.step1.btn_import_roster_excel",
        "leader.step1.btn_manage_models",
        "leader.step1.btn_reload_dict",
        "leader.step1.btn_reload_staff",
        "leader.step2.btn_config_bom_filter",
        "leader.step2.btn_standalone_filter",
        "leader.step2.btn_visual_filter",
        "leader.step4.btn_filter_discrepancies",
        "leader.step4.btn_update_both",
        "leader.step4.btn_update_plm",
        "leader.step4.btn_update_r3",
        "member.btn_update_bom",
        "member_roster.btn_add",
        "member_roster.btn_delete",
        "member_roster.btn_export_excel",
        "member_roster.btn_import_excel",
        "member_roster.btn_open_excel",
        "member_roster.btn_update",
    ]
    c1, c2, c3, c4 = chr(0x1F000), chr(0x1FAFF), chr(0x2600), chr(0x27BF)
    emoji_pat = re.compile(rf"^\s*[{c1}-{c2}{c3}-{c4}]")

    for lang in ("vi", "ja", "zh"):
        catalog = json.loads((LOCALES_DIR / f"{lang}.json").read_text(encoding="utf-8"))
        for key in icon_button_keys:
            val = catalog[key]
            assert not emoji_pat.match(val), f"Key '{key}' in '{lang}' still has a leading emoji: {val!r}"


def test_dark_mode_synchronization_on_steppers_and_views(qapp, tmp_path: Path):
    """Verify WizardStepHeader, MemberWorkflowStepper, and Step4ComparisonReportingWidget adapt to Dark Mode."""
    theme_mgr = get_theme_manager()
    orig_theme = theme_mgr.current_theme
    try:
        theme_mgr.set_theme("dark", save_preference=False, apply_stylesheet=False)
        header = WizardStepHeader()
        header.set_step_completed(0, True)
        header.set_active_step(1)
        # Completed button (idx 0) and pending button (idx 2) should use dark backgrounds
        assert "#064E3B" in header._buttons[0].styleSheet()
        assert "#1E293B" in header._buttons[2].styleSheet()

        stepper = MemberWorkflowStepper()
        assert "#1E293B" in stepper.styleSheet()

        step4 = Step4ComparisonReportingWidget(LeaderSessionState(base_dir=tmp_path))
        assert "#0F172A" in step4.t1_browser.styleSheet()
        assert "#0F172A" in step4.t2_browser.styleSheet()
        header.close()
        stepper.close()
        step4.close()
    finally:
        theme_mgr.set_theme(orig_theme, save_preference=False, apply_stylesheet=False)
        get_i18n().set_language("vi")
        qapp.processEvents()


def test_no_black_on_black_widgets_in_light_and_dark_themes(qapp, tmp_path: Path):
    """Verify QPalette, QSS, QDateEdit, QSpinBox, QScrollArea, and QListWidget never render black text on dark background."""
    from PyQt6.QtGui import QPalette
    from src.gui.leader_view import LeaderWorkspaceView, ModelMachineManagerDialog, Step2DataSourcingWidget
    from src.gui.member_roster_dialog import SelectMachinesDialog
    from src.gui.pcd_plan_dialog import PCDPlanScanDialog
    from src.gui.plm_download_dialog import PLMDownloadDialog
    from src.gui.settings_dialog import SettingsDialog
    from src.gui.standalone_bom_filter_dialog import StandaloneBOMFilterDialog
    from src.gui.styles.tokens import calculate_contrast_ratio

    theme_mgr = get_theme_manager()
    orig_theme = theme_mgr.current_theme
    try:
        for mode in ("light", "dark"):
            theme_mgr.set_theme(mode, save_preference=False, apply_stylesheet=True)
            pal = qapp.palette()
            win_bg = pal.color(QPalette.ColorGroup.Active, QPalette.ColorRole.Window).name()
            base_bg = pal.color(QPalette.ColorGroup.Active, QPalette.ColorRole.Base).name()
            text_fg = pal.color(QPalette.ColorGroup.Active, QPalette.ColorRole.Text).name()
            win_fg = pal.color(QPalette.ColorGroup.Active, QPalette.ColorRole.WindowText).name()

            assert calculate_contrast_ratio(text_fg, base_bg) >= 7.0, (
                f"Low contrast in {mode} mode Base/Text: {text_fg} on {base_bg}"
            )
            assert calculate_contrast_ratio(win_fg, win_bg) >= 7.0, (
                f"Low contrast in {mode} mode Window/WindowText: {win_fg} on {win_bg}"
            )

            qss = theme_mgr.get_stylesheet(mode)
            for selector in (
                "QDateEdit",
                "QSpinBox",
                "QCalendarWidget",
                "QListWidget",
                "QTextBrowser",
                "QScrollArea",
                "QWidget#scroll_content",
            ):
                assert selector in qss, f"Missing {selector} rule in {mode}_theme.qss"

        # Switch back to Light Mode and verify key dialogs/views have proper scroll_content object names & styles
        theme_mgr.set_theme("light", save_preference=False, apply_stylesheet=True)

        state = LeaderSessionState(base_dir=tmp_path, model_name="Virgo")
        step2 = Step2DataSourcingWidget(state)
        step2.radio_individual_date.setChecked(True)
        if step2.sourcing_table.rowCount() > 0:
            cell_dt = step2.sourcing_table.cellWidget(0, 2)
            if cell_dt is not None:
                assert "background-color: #FFFFFF" in cell_dt.styleSheet()
                assert "color: #0F172A" in cell_dt.styleSheet()
        step2.close()

        plm_dlg = PLMDownloadDialog(default_dir=tmp_path)
        scroll_contents = [
            w for w in plm_dlg.findChildren(QWidget) if w.objectName() == "scroll_content"
        ]
        assert len(scroll_contents) >= 1
        plm_dlg.close()

        sel_dlg = SelectMachinesDialog(["Virgo", "Spica"], ["Virgo"])
        assert sel_dlg.list_widget.count() >= 2
        sel_dlg.close()

        std_dlg = StandaloneBOMFilterDialog(initial_path=tmp_path)
        assert "QLineEdit, QComboBox" in std_dlg.styleSheet()
        std_dlg.close()
    finally:
        theme_mgr.set_theme(orig_theme, save_preference=False, apply_stylesheet=True)
        qapp.processEvents()
