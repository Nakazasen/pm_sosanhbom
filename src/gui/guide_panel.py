"""The virtual BOM employee: a panel beside the work area that shows each job step by step.

The words come from `src/services/guide_topics.py`, so this panel, the printed guide and AIOS_WorkLens always agree.
"""

from __future__ import annotations

import html
import re
import unicodedata
from typing import Any

from PyQt6.QtCore import QRect, QSize, Qt, QTimer, pyqtSignal
from PyQt6.QtGui import QIcon
from PyQt6.QtWidgets import (
    QAbstractButton,
    QApplication,
    QComboBox,
    QDialog,
    QDockWidget,
    QFileDialog,
    QFrame,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QListWidget,
    QListWidgetItem,
    QMenuBar,
    QMessageBox,
    QPushButton,
    QScrollArea,
    QStackedWidget,
    QTabBar,
    QVBoxLayout,
    QWidget,
)

from src.core.path_utils import get_asset_path
from src.gui.styles import get_theme_manager
from src.services.guide_topics import ROLE_TITLES, button_label, is_label, render_topics
from src.ui.i18n import get_i18n, t

AVATAR_FILE = "staff_so_sanh_bom.svg"
# Buttons whose words change with their state
SAME_BUTTON = {"app.action.theme_light": ("app.action.theme_dark",)}
# Jobs that belong to the screen in front of the user: leader steps 1-4, then the member screen
SCREEN_TOPICS: dict[str, tuple[str, ...]] = {
    "leader1": ("leader_flow", "new_project", "resume", "pcd_plan", "roster", "new_model", "first_setup"),
    "leader2": ("download_filter", "import_files", "confirm_rule_set", "filter_existing", "edit_rules"),
    "leader3": ("collect", "find_ng"),
    "leader4": ("build_bom", "find_ng", "read_result", "explain_k", "batch_update", "report_email", "jig_4m", "undo"),
    "member": ("enter_cttt", "msi_labels", "check_submit", "unlock", "read_result"),
}


def fold(text: str) -> str:
    """Lower case without accents, so `cap nhat` finds `Cập nhật`."""
    plain = unicodedata.normalize("NFD", text.lower().replace("đ", "d"))
    return unicodedata.normalize("NFC", re.sub(r"[\u0300-\u036f]", "", plain))


def search_topics(topics: list[dict[str, Any]], query: str, lang: str) -> list[dict[str, Any]]:
    """Topics holding every word of the question, best match first; the title counts most, then the search phrases."""
    words = [w for w in re.split(r"[\s?？、。,]+", fold(query)) if w]
    ranked = []
    for order, topic in enumerate(topics):
        title = fold(topic["title"][lang])
        keys = fold(" | ".join(topic["keys"]))
        body = fold(" ".join(step[lang] for step in topic["steps"]))
        hits = [4 if w in title else 3 if w in keys else 1 if w in body else 0 for w in words]
        needed = len(words) if len(words) < 4 else len(words) - len(words) // 3  # long questions carry filler words
        if sum(1 for h in hits if h) >= needed:
            ranked.append((-sum(hits), order, topic))
    return [topic for _score, _order, topic in sorted(ranked, key=lambda r: r[:2])]


def _rich(text: str) -> str:
    text = html.escape(text, quote=False)
    text = re.sub(r"\*\*(.+?)\*\*", r"<b>\1</b>", text)
    return re.sub(r"`([^`]+)`", r"<b><code>\1</code></b>", text)


class _Spotlight(QFrame):
    """A frame that blinks around the real button for a few seconds; clicks pass through it."""

    def __init__(self, target: QWidget, rect: QRect) -> None:
        window = target.window()
        super().__init__(window)
        self.setObjectName("guideSpotlight")
        self.setAttribute(Qt.WidgetAttribute.WA_TransparentForMouseEvents)
        self.setStyleSheet("#guideSpotlight { border: 4px solid #E60012; border-radius: 8px; background: transparent; }")
        self.setGeometry(QRect(target.mapTo(window, rect.topLeft()), rect.size()).adjusted(-6, -6, 6, 6))
        self.show()
        self.raise_()
        self._ticks = 0
        self._timer = QTimer(self)
        self._timer.timeout.connect(self._blink)
        self._timer.start(350)

    def _blink(self) -> None:
        self._ticks += 1
        self.setVisible(self._ticks % 2 == 0)
        if self._ticks >= 11:
            self._timer.stop()
            self.deleteLater()


def find_control(text: str) -> tuple[QWidget, QRect] | None:
    """The visible button, tab, choice, menu or window named by the i18n `text`, looking in the active window first."""
    active = QApplication.activeModalWidget() or QApplication.activeWindow()
    windows = [w for w in QApplication.topLevelWidgets() if w.isVisible()]
    windows.sort(key=lambda w: w is not active)
    for window in windows:
        for tabs in window.findChildren(QTabBar):
            for i in range(tabs.count()):
                if tabs.isVisible() and is_label(tabs.tabText(i), text):
                    return tabs, tabs.tabRect(i)
        for button in window.findChildren(QAbstractButton):
            if button.isVisible() and is_label(button.text(), text) and not button.property("guide_own"):
                return button, button.rect()
        for combo in window.findChildren(QComboBox):
            if combo.isVisible() and any(is_label(combo.itemText(i), text) for i in range(combo.count())):
                return combo, combo.rect()
        for bar in window.findChildren(QMenuBar):
            for action in bar.actions():
                inside = [a.text() for a in action.menu().actions()] if action.menu() else []
                if bar.isVisible() and any(is_label(name, text) for name in (action.text(), *inside)):
                    return bar, bar.actionGeometry(action)
        if isinstance(window, QDialog) and is_label(window.windowTitle(), text):
            return window, window.rect().adjusted(8, 8, -8, -8)
    return None


class _DialogGuide(QWidget):
    """The same job beside an open dialog: a modal dialog blocks the main window, but not its own children."""

    def __init__(self, dialog: QDialog, topic_id: str) -> None:
        super().__init__(dialog, Qt.WindowType.Tool | Qt.WindowType.WindowTitleHint | Qt.WindowType.WindowCloseButtonHint)
        self.setAttribute(Qt.WidgetAttribute.WA_ShowWithoutActivating)
        self.setWindowTitle(t("guide.title"))
        layout = QVBoxLayout(self)
        layout.setContentsMargins(0, 0, 0, 0)
        self.panel = GuidePanel(self, follow_dialogs=False)
        self.panel.setTitleBarWidget(QWidget())
        layout.addWidget(self.panel)
        self.panel.show_topic(topic_id)
        frame, area = dialog.frameGeometry(), dialog.screen().availableGeometry()
        width, height = 340, min(max(frame.height(), 460), area.height() - 60)
        right = frame.right() + 8
        left = right if right + width <= area.right() else max(area.left(), frame.left() - width - 8)
        if left < frame.right() and left + width > frame.left():  # no room beside it: keep to the screen edge
            left = area.right() - width
        self.setGeometry(left, max(area.top() + 30, min(frame.top() + 30, area.bottom() - height)), width, height)


class GuidePanel(QDockWidget):
    """Dock with the virtual employee, a search box, the job list and the steps of one job."""

    open_full_guide = pyqtSignal()

    def __init__(self, parent: QWidget | None = None, *, follow_dialogs: bool = True) -> None:
        super().__init__(parent)
        self.setObjectName("guidePanel")
        self.setAllowedAreas(Qt.DockWidgetArea.RightDockWidgetArea | Qt.DockWidgetArea.LeftDockWidgetArea)
        self._topics = render_topics(get_i18n().catalogs)
        self._screen = "leader1"
        self._topic_id: str | None = None

        body = QWidget(self)
        body.setObjectName("guideBody")
        layout = QVBoxLayout(body)
        layout.setContentsMargins(10, 10, 10, 10)
        layout.setSpacing(8)

        head = QHBoxLayout()
        self.lbl_avatar = QLabel()
        self.lbl_avatar.setFixedSize(76, 76)
        avatar = get_asset_path(AVATAR_FILE)
        if avatar:
            self.lbl_avatar.setPixmap(QIcon(str(avatar)).pixmap(QSize(76, 76), self.devicePixelRatioF()))
        head.addWidget(self.lbl_avatar)
        self.lbl_hello = QLabel()
        self.lbl_hello.setWordWrap(True)
        head.addWidget(self.lbl_hello, 1)
        layout.addLayout(head)

        self.txt_search = QLineEdit()
        self.txt_search.setClearButtonEnabled(True)
        self.txt_search.setMinimumHeight(34)
        self.txt_search.textChanged.connect(self._on_search)
        self.txt_search.returnPressed.connect(self._open_first)
        layout.addWidget(self.txt_search)

        self.stack = QStackedWidget()
        self.list_topics = QListWidget()
        self.list_topics.setWordWrap(True)
        self.list_topics.setTextElideMode(Qt.TextElideMode.ElideNone)
        self.list_topics.setResizeMode(QListWidget.ResizeMode.Adjust)
        self.list_topics.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        self.list_topics.itemClicked.connect(self._on_item)
        self.list_topics.itemActivated.connect(self._on_item)
        self.stack.addWidget(self.list_topics)

        page = QWidget()
        page_layout = QVBoxLayout(page)
        page_layout.setContentsMargins(0, 0, 0, 0)
        self.btn_back = QPushButton()
        self.btn_back.clicked.connect(self.show_list)
        page_layout.addWidget(self.btn_back)
        self.scroll = QScrollArea()
        self.scroll.setWidgetResizable(True)
        self.scroll.setFrameShape(QFrame.Shape.NoFrame)
        self.scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        page_layout.addWidget(self.scroll, 1)
        self.stack.addWidget(page)
        layout.addWidget(self.stack, 1)

        self.lbl_note = QLabel()
        self.lbl_note.setWordWrap(True)
        self.lbl_note.hide()
        layout.addWidget(self.lbl_note)
        self.btn_full = QPushButton()
        self.btn_full.clicked.connect(self.open_full_guide.emit)
        layout.addWidget(self.btn_full)
        for own in (self.btn_back, self.btn_full):
            own.setProperty("guide_own", True)
        self.setWidget(body)
        self.setMinimumWidth(300)

        get_theme_manager().theme_changed.connect(self._on_theme)
        get_i18n().subscribe(self.retranslate_ui)
        self._follow_dialogs = follow_dialogs
        if follow_dialogs:
            QApplication.instance().focusWindowChanged.connect(self._on_focus_window)
        self.retranslate_ui()

    def _on_focus_window(self, _window: object) -> None:
        """When a dialog opens during a job, show the steps next to it (once per dialog)."""
        dialog = QApplication.activeModalWidget()
        if not self._topic_id or self.isHidden() or not isinstance(dialog, QDialog):
            return
        if isinstance(dialog, (QMessageBox, QFileDialog)) or dialog.property("guide_shown"):
            return
        dialog.setProperty("guide_shown", True)
        _DialogGuide(dialog, self._topic_id).show()

    # ---- What is shown ---------------------------------------------------------------------------------------

    def retranslate_ui(self, *_args: object) -> None:
        self.setWindowTitle(t("guide.title"))
        self.lbl_hello.setText("<br>".join((_rich(f"**{t('guide.name')}**"), _rich(t("guide.hello")))))
        self.txt_search.setPlaceholderText(t("guide.search"))
        self.btn_back.setText(t("guide.back"))
        self.btn_full.setText(t("guide.full"))
        self._fill_list()
        if self._topic_id:
            self.show_topic(self._topic_id)

    def _on_theme(self, _theme: str) -> None:
        self._fill_list()
        if self._topic_id:
            self.show_topic(self._topic_id)

    def set_screen(self, screen: str) -> None:
        """Put the jobs of the current screen first."""
        if screen in SCREEN_TOPICS and screen != self._screen:
            self._screen = screen
            self._fill_list()

    def _heading(self, text: str) -> None:
        item = QListWidgetItem(text)
        item.setFlags(Qt.ItemFlag.NoItemFlags)
        font = item.font()
        font.setBold(True)
        item.setFont(font)
        self.list_topics.addItem(item)

    def _row(self, topic: dict[str, Any]) -> None:
        item = QListWidgetItem("›  " + topic["title"][get_i18n().current_language])
        item.setData(Qt.ItemDataRole.UserRole, topic["id"])
        item.setToolTip(topic["title"][get_i18n().current_language])
        self.list_topics.addItem(item)

    def _fill_list(self) -> None:
        lang = get_i18n().current_language
        self.list_topics.clear()
        query = self.txt_search.text().strip()
        if query:
            found = search_topics(self._topics, query, lang)
            self._heading(t("guide.found", count=len(found)) if found else t("guide.not_found"))
            for topic in found:
                self._row(topic)
            return
        by_id = {topic["id"]: topic for topic in self._topics}
        here = SCREEN_TOPICS[self._screen]
        self._heading(t("guide.this_screen"))
        for tid in here:
            self._row(by_id[tid])
        for role in ("member", "leader", "everyone"):
            rest = [topic for topic in self._topics if topic["role"] == role and topic["id"] not in here]
            if rest:
                self._heading(ROLE_TITLES[role][lang])
                for topic in rest:
                    self._row(topic)

    def _on_search(self, _text: str) -> None:
        self.show_list()
        self._fill_list()

    def _open_first(self) -> None:
        for i in range(self.list_topics.count()):
            if self.list_topics.item(i).data(Qt.ItemDataRole.UserRole):
                self._on_item(self.list_topics.item(i))
                return

    def _on_item(self, item: QListWidgetItem) -> None:
        tid = item.data(Qt.ItemDataRole.UserRole)
        if tid:
            self.show_topic(tid)

    def show_list(self) -> None:
        self._topic_id = None
        self.lbl_note.hide()
        self.stack.setCurrentIndex(0)

    def show_topic(self, topic_id: str) -> None:
        """Show one job, one card per step."""
        lang = get_i18n().current_language
        topic = next(topic for topic in self._topics if topic["id"] == topic_id)
        self._topic_id = topic_id
        self.lbl_note.hide()
        dark = get_theme_manager().is_dark()
        card_bg, line = ("#1E293B", "#334155") if dark else ("#FFFFFF", "#CBD5E1")

        page = QWidget()
        column = QVBoxLayout(page)
        column.setContentsMargins(0, 4, 6, 4)
        column.setSpacing(8)
        title = QLabel(f"<h3>{html.escape(topic['title'][lang])}</h3>")
        title.setWordWrap(True)
        column.addWidget(title)
        for number, step in enumerate(topic["steps"], start=1):
            card = QFrame()
            card.setObjectName("guideStep")
            card.setStyleSheet(f"#guideStep {{ background: {card_bg}; border: 1px solid {line}; border-radius: 8px; }}")
            inner = QVBoxLayout(card)
            inner.setContentsMargins(10, 8, 10, 8)
            row = QHBoxLayout()
            badge = QLabel(str(number))
            badge.setFixedSize(26, 26)
            badge.setAlignment(Qt.AlignmentFlag.AlignCenter)
            badge.setStyleSheet("background: #22704F; color: white; border-radius: 13px; font-weight: bold;")
            row.addWidget(badge, 0, Qt.AlignmentFlag.AlignTop)
            text = QLabel(_rich(step[lang]))
            text.setWordWrap(True)
            text.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
            row.addWidget(text, 1)
            inner.addLayout(row)
            if step["control"]:
                show = QPushButton(t("guide.show_me"))
                show.setProperty("guide_own", True)
                show.clicked.connect(lambda _checked=False, key=step["control"]: self.point_at(key))
                inner.addWidget(show, 0, Qt.AlignmentFlag.AlignRight)
            column.addWidget(card)
        column.addStretch(1)
        self.scroll.setWidget(page)
        self.stack.setCurrentIndex(1)

    def point_at(self, control: str) -> bool:
        """Blink a frame around the real button, or say why it is not on the screen yet."""
        texts = [get_i18n().catalogs[get_i18n().current_language][key] for key in (control, *SAME_BUTTON.get(control, ()))]
        found = next(filter(None, map(find_control, texts)), None)
        if found is None:
            self.lbl_note.setText(t("guide.not_on_screen", name=button_label(texts[0])))
            self.lbl_note.show()
            return False
        self.lbl_note.hide()
        widget, rect = found
        parent = widget.parentWidget()
        while parent is not None:
            if isinstance(parent, QScrollArea):
                parent.ensureWidgetVisible(widget)
            parent = parent.parentWidget()
        _Spotlight(widget, rect)
        return True

    def release(self) -> None:
        """Detach from the application-wide signals before the main window goes away."""
        try:
            get_theme_manager().theme_changed.disconnect(self._on_theme)
        except (TypeError, RuntimeError):
            pass
        if self._follow_dialogs:
            try:
                QApplication.instance().focusWindowChanged.disconnect(self._on_focus_window)
            except (AttributeError, TypeError, RuntimeError):
                pass
        get_i18n().unsubscribe(self.retranslate_ui)
