"""The virtual BOM employee inside the program: right answers, real buttons, three languages."""

from __future__ import annotations

from pathlib import Path

import pytest
from PyQt6.QtCore import QTimer
from PyQt6.QtWidgets import QApplication, QComboBox, QDialog, QMainWindow, QPushButton, QVBoxLayout

from src.core.path_utils import get_asset_path
from src.gui.app import SSBOMMainWindow
from src.gui.guide_panel import AVATAR_FILE, SCREEN_TOPICS, GuidePanel, _DialogGuide, find_control, search_topics
from src.gui.styles import get_theme_manager
from src.services.guide_topics import GUIDE_TOPICS, LANGS, render_topics
from src.ui.i18n import get_i18n, t


@pytest.fixture
def panel(qapp):
    dock = GuidePanel()
    yield dock
    dock.release()
    get_i18n().set_language("vi")
    dock.deleteLater()


def test_every_topic_opens_in_every_language(panel: GuidePanel) -> None:
    for lang in LANGS:
        get_i18n().set_language(lang)
        for topic in GUIDE_TOPICS:
            panel.show_topic(topic["id"])
            shown = [b for b in panel.scroll.widget().findChildren(QPushButton)]
            assert len(shown) == sum(1 for step in topic["steps"] if step[0])


def test_screen_suggestions_exist_and_avatar_is_bundled() -> None:
    known = {topic["id"] for topic in GUIDE_TOPICS}
    assert {tid for ids in SCREEN_TOPICS.values() for tid in ids} <= known
    assert get_asset_path(AVATAR_FILE) is not None


@pytest.mark.parametrize(
    "question, topic_id",
    [
        ("bắt đầu từ đâu", "leader_flow"),
        ("cap nhat nhieu bom", "batch_update"),
        ("file lưu ở đâu", "where_files"),
        ("tai plm", "download_filter"),
        ("them nguoi", "roster"),
        ("mã máy mới", "new_model"),
        ("bị khóa", "file_locked"),
        ("nhap msi", "msi_labels"),
        ("gui mail quan ly", "report_email"),
        ("NG là gì", "read_result"),
        ("bi treo", "report_bug"),
        ("sửa luật", "edit_rules"),
    ],
)
def test_common_questions_find_the_right_job(question: str, topic_id: str) -> None:
    found = search_topics(render_topics(get_i18n().catalogs), question, "vi")
    assert topic_id in [topic["id"] for topic in found[:3]]


def test_point_at_frames_the_real_button_or_explains(qapp, panel: GuidePanel) -> None:
    window = QMainWindow()
    window.setCentralWidget(QPushButton(t("leader.step3.btn_scan_now")))
    window.show()
    try:
        assert panel.point_at("leader.step3.btn_scan_now") is True
        assert panel.lbl_note.isHidden()
        window.hide()
        assert panel.point_at("leader.step3.btn_scan_now") is False
        assert not panel.lbl_note.isHidden()
        assert find_control("") is None
    finally:
        window.close()


def test_main_window_shows_guide_button_first_and_follows_the_screen(qapp, tmp_path: Path) -> None:
    window = SSBOMMainWindow(base_dir=tmp_path, config_path=tmp_path / "settings.json")
    try:
        assert window.toolbar.actions()[0] is window.action_guide_panel
        window.tabs.setCurrentWidget(window.member_view)
        assert window.guide_panel._screen == "member"
        window.tabs.setCurrentWidget(window.leader_view)
        assert window.guide_panel._screen == "leader1"
        before = get_theme_manager().receivers(get_theme_manager().theme_changed)
    finally:
        window.close()
    assert get_theme_manager().receivers(get_theme_manager().theme_changed) < before


def test_buttons_with_a_number_and_list_choices_are_found(qapp, panel: GuidePanel) -> None:
    dialog = QDialog()
    layout = QVBoxLayout(dialog)
    layout.addWidget(QPushButton(t("bom_batch.run", count=4)))
    combo = QComboBox()
    combo.addItem(t("rule_set.no_filter"))
    layout.addWidget(combo)
    dialog.setWindowTitle(t("rule_set.title"))
    dialog.show()
    try:
        for control in ("bom_batch.run", "rule_set.no_filter", "rule_set.title"):
            assert panel.point_at(control), control
    finally:
        dialog.close()


def test_steps_follow_the_user_into_a_modal_dialog(qapp) -> None:
    window = QMainWindow()
    guide = GuidePanel(window)
    window.show()
    guide.show_topic("batch_update")
    dialog = QDialog(window)
    seen: list[tuple[str | None, bool]] = []

    def look() -> None:
        guide._on_focus_window(None)
        guide._on_focus_window(None)  # focus moves often: one helper per dialog
        helpers = dialog.findChildren(_DialogGuide)
        seen.extend((h.panel._topic_id, h.isVisible()) for h in helpers)
        dialog.reject()

    QTimer.singleShot(50, look)
    try:
        dialog.exec()
        assert seen == [("batch_update", True)]
        assert QApplication.activeModalWidget() is None
    finally:
        guide.release()
        window.close()
