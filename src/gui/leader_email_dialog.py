"""Rich-Text Outlook Email Editor & Preview Dialog extracted from `leader_view.py`."""

from __future__ import annotations

from typing import Any

from PyQt6.QtCore import Qt, pyqtSignal
from PyQt6.QtGui import QColor, QFont
from PyQt6.QtWidgets import (
    QDialog,
    QFrame,
    QGroupBox,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QMessageBox,
    QPushButton,
    QVBoxLayout,
    QWidget,
)

from src.gui.styles import (
    apply_smart_dialog_geometry,
    ensure_window_fits_screen,
    get_theme_manager,
)
from src.gui.styles.widgets import NoScrollComboBox
from src.reporting.outlook_mailer import EmailPreview, OutlookMailer
from src.ui.i18n import get_i18n, t


class RichEmailEditorWidget(QWidget):
    """Word/Outlook-style rich-text HTML email editor with formatting toolbar."""

    content_changed = pyqtSignal()

    def __init__(
        self,
        parent: QWidget | None = None,
        reset_callback: Any | None = None,
        expand_callback: Any | None = None,
        popup_callback: Any | None = None,
    ) -> None:
        super().__init__(parent)
        self._reset_callback = reset_callback
        self._expand_callback = expand_callback
        self._popup_callback = popup_callback
        self._is_expanded = False
        self._template_html = ""
        self._user_modified = False
        self._is_setting_html = False
        self._init_ui()
        get_i18n().subscribe(self.retranslate_ui)

    def _init_ui(self) -> None:
        from PyQt6.QtWidgets import QTextEdit

        layout = QVBoxLayout(self)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.setSpacing(4)

        # Formatting Toolbar
        self.toolbar_frame = QFrame()
        is_dark = get_theme_manager().is_dark()
        tb_bg = "#1E293B" if is_dark else "#F1F5F9"
        tb_bd = "#334155" if is_dark else "#CBD5E1"
        self.toolbar_frame.setStyleSheet(
            f"QFrame {{ background-color: {tb_bg}; border: 1px solid {tb_bd}; border-radius: 4px; }}"
        )
        tb = QHBoxLayout(self.toolbar_frame)
        tb.setContentsMargins(6, 3, 6, 3)
        tb.setSpacing(4)

        self.combo_font = NoScrollComboBox()
        self.combo_font.addItems(["Times New Roman", "Calibri", "Segoe UI", "Arial", "Tahoma"])
        self.combo_font.setCurrentText("Times New Roman")
        self.combo_font.setMinimumWidth(115)
        self.combo_font.currentTextChanged.connect(self._on_font_family_changed)
        tb.addWidget(self.combo_font)

        self.combo_size = NoScrollComboBox()
        self.combo_size.addItems(["9", "10", "11", "12", "13", "14", "16", "18", "20", "24"])
        self.combo_size.setCurrentText("12")
        self.combo_size.setMinimumWidth(52)
        self.combo_size.currentTextChanged.connect(self._on_font_size_changed)
        tb.addWidget(self.combo_size)

        btn_style = (
            "QPushButton { padding: 3px 7px; font-size: 11px; border: 1px solid #94A3B8; "
            "border-radius: 3px; background-color: #FFFFFF; color: #0F172A; }"
            "QPushButton:hover { background-color: #E2E8F0; }"
            "QPushButton:checked { background-color: #BFDBFE; border-color: #2563EB; }"
        )

        self.btn_bold = QPushButton(t("leader.email_editor.btn_bold"))
        self.btn_bold.setToolTip(t("leader.email_editor.tip_bold"))
        self.btn_bold.setStyleSheet(btn_style + "QPushButton { font-weight: bold; }")
        self.btn_bold.clicked.connect(self._toggle_bold)
        tb.addWidget(self.btn_bold)

        self.btn_italic = QPushButton(t("leader.email_editor.btn_italic"))
        self.btn_italic.setToolTip(t("leader.email_editor.tip_italic"))
        self.btn_italic.setStyleSheet(btn_style + "QPushButton { font-style: italic; }")
        self.btn_italic.clicked.connect(self._toggle_italic)
        tb.addWidget(self.btn_italic)

        self.btn_underline = QPushButton(t("leader.email_editor.btn_underline"))
        self.btn_underline.setToolTip(t("leader.email_editor.tip_underline"))
        self.btn_underline.setStyleSheet(btn_style + "QPushButton { text-decoration: underline; }")
        self.btn_underline.clicked.connect(self._toggle_underline)
        tb.addWidget(self.btn_underline)

        self.btn_color = QPushButton(t("leader.email_editor.btn_color"))
        self.btn_color.setToolTip(t("leader.email_editor.tip_color"))
        self.btn_color.setStyleSheet(btn_style + "QPushButton { color: #DC2626; font-weight: bold; }")
        self.btn_color.clicked.connect(self._choose_text_color)
        tb.addWidget(self.btn_color)

        self.btn_highlight = QPushButton(t("leader.email_editor.btn_highlight"))
        self.btn_highlight.setToolTip(t("leader.email_editor.tip_highlight"))
        self.btn_highlight.setStyleSheet(
            "QPushButton { padding: 3px 7px; font-size: 11px; border: 1px solid #CA8A04; "
            "border-radius: 3px; background-color: #FFF176; color: #000000; font-weight: bold; }"
            "QPushButton:hover { background-color: #FDE047; }"
        )
        self.btn_highlight.clicked.connect(self._apply_yellow_highlight)
        tb.addWidget(self.btn_highlight)

        self.btn_clear_hl = QPushButton(t("leader.email_editor.btn_clear_hl"))
        self.btn_clear_hl.setToolTip(t("leader.email_editor.tip_clear_hl"))
        self.btn_clear_hl.setStyleSheet(btn_style)
        self.btn_clear_hl.clicked.connect(self._clear_highlight)
        tb.addWidget(self.btn_clear_hl)

        self.btn_align_left = QPushButton(t("leader.email_editor.btn_align_left"))
        self.btn_align_left.setToolTip(t("leader.email_editor.tip_align_left"))
        self.btn_align_left.setStyleSheet(btn_style)
        self.btn_align_left.clicked.connect(lambda: self.editor.setAlignment(Qt.AlignmentFlag.AlignLeft))
        tb.addWidget(self.btn_align_left)

        self.btn_align_center = QPushButton(t("leader.email_editor.btn_align_center"))
        self.btn_align_center.setToolTip(t("leader.email_editor.tip_align_center"))
        self.btn_align_center.setStyleSheet(btn_style)
        self.btn_align_center.clicked.connect(lambda: self.editor.setAlignment(Qt.AlignmentFlag.AlignCenter))
        tb.addWidget(self.btn_align_center)

        self.btn_align_right = QPushButton(t("leader.email_editor.btn_align_right"))
        self.btn_align_right.setToolTip(t("leader.email_editor.tip_align_right"))
        self.btn_align_right.setStyleSheet(btn_style)
        self.btn_align_right.clicked.connect(lambda: self.editor.setAlignment(Qt.AlignmentFlag.AlignRight))
        tb.addWidget(self.btn_align_right)

        self.btn_bullet = QPushButton(t("leader.email_editor.btn_bullet"))
        self.btn_bullet.setToolTip(t("leader.email_editor.tip_bullet"))
        self.btn_bullet.setStyleSheet(btn_style)
        self.btn_bullet.clicked.connect(self._insert_bullet_list)
        tb.addWidget(self.btn_bullet)

        self.btn_numbered = QPushButton(t("leader.email_editor.btn_numbered"))
        self.btn_numbered.setToolTip(t("leader.email_editor.tip_numbered"))
        self.btn_numbered.setStyleSheet(btn_style)
        self.btn_numbered.clicked.connect(self._insert_numbered_list)
        tb.addWidget(self.btn_numbered)

        self.btn_table = QPushButton(t("leader.email_editor.btn_table"))
        self.btn_table.setToolTip(t("leader.email_editor.tip_table"))
        self.btn_table.setStyleSheet(btn_style)
        self.btn_table.clicked.connect(self._insert_table)
        tb.addWidget(self.btn_table)

        tb.addStretch()

        self.btn_reset = QPushButton(t("leader.email_editor.btn_reset_template"))
        self.btn_reset.setToolTip(t("leader.email_editor.tip_reset_template"))
        self.btn_reset.setStyleSheet(
            "QPushButton { padding: 3px 8px; font-size: 11px; border: 1px solid #0284C7; "
            "border-radius: 3px; background-color: #E0F2FE; color: #0369A1; font-weight: bold; }"
            "QPushButton:hover { background-color: #BAE6FD; }"
        )
        self.btn_reset.clicked.connect(self.reset_to_template)
        tb.addWidget(self.btn_reset)

        self.btn_expand = QPushButton(t("leader.email_editor.btn_expand"))
        self.btn_expand.setToolTip(t("leader.email_editor.tip_expand"))
        self.btn_expand.setStyleSheet(
            "QPushButton { padding: 3px 8px; font-size: 11px; border: 1px solid #7C3AED; "
            "border-radius: 3px; background-color: #EDE9FE; color: #5B21B6; font-weight: bold; }"
            "QPushButton:hover { background-color: #DDD6FE; }"
        )
        self.btn_expand.clicked.connect(self._on_expand_clicked)
        self.btn_expand.setVisible(callable(self._expand_callback))
        tb.addWidget(self.btn_expand)

        self.btn_popup = QPushButton(t("leader.email_editor.btn_popup"))
        self.btn_popup.setToolTip(t("leader.email_editor.tip_popup"))
        self.btn_popup.setStyleSheet(
            "QPushButton { padding: 3px 8px; font-size: 11px; border: 1px solid #059669; "
            "border-radius: 3px; background-color: #D1FAE5; color: #065F46; font-weight: bold; }"
            "QPushButton:hover { background-color: #A7F3D0; }"
        )
        self.btn_popup.clicked.connect(self._on_popup_clicked)
        self.btn_popup.setVisible(callable(self._popup_callback))
        tb.addWidget(self.btn_popup)

        layout.addWidget(self.toolbar_frame)

        # Editable Rich-Text Area
        self.editor = QTextEdit()
        self.editor.setAcceptRichText(True)
        self.editor.setReadOnly(False)
        self.apply_theme(is_dark)
        self.editor.textChanged.connect(self._on_editor_text_changed)
        layout.addWidget(self.editor, stretch=1)

    def apply_theme(self, is_dark: bool | None = None) -> None:
        if is_dark is None:
            is_dark = get_theme_manager().is_dark()
        tb_bg = "#1E293B" if is_dark else "#F1F5F9"
        tb_bd = "#334155" if is_dark else "#CBD5E1"
        self.toolbar_frame.setStyleSheet(
            f"QFrame {{ background-color: {tb_bg}; border: 1px solid {tb_bd}; border-radius: 4px; }}"
        )
        bg = "#0F172A" if is_dark else "#FFFFFF"
        fg = "#F8FAFC" if is_dark else "#1E293B"
        bd = "#334155" if is_dark else "#CBD5E1"
        qss = (
            f"QTextEdit {{ background-color: {bg}; color: {fg}; "
            f"border: 1px solid {bd}; border-radius: 6px; padding: 10px; "
            f"font-family: 'Times New Roman', Times, serif; font-size: 13pt; }}"
        )
        self.editor.setStyleSheet(qss)
        self.setStyleSheet(qss)

    def _on_expand_clicked(self) -> None:
        if callable(self._expand_callback):
            expanded = bool(self._expand_callback())
            self.set_expanded_state(expanded)

    def _on_popup_clicked(self) -> None:
        if callable(self._popup_callback):
            self._popup_callback()

    def set_expanded_state(self, expanded: bool) -> None:
        self._is_expanded = expanded
        self.btn_expand.setText(
            t("leader.email_editor.btn_collapse") if expanded else t("leader.email_editor.btn_expand")
        )

    def retranslate_ui(self) -> None:
        self.btn_bold.setText(t("leader.email_editor.btn_bold"))
        self.btn_bold.setToolTip(t("leader.email_editor.tip_bold"))
        self.btn_italic.setText(t("leader.email_editor.btn_italic"))
        self.btn_italic.setToolTip(t("leader.email_editor.tip_italic"))
        self.btn_underline.setText(t("leader.email_editor.btn_underline"))
        self.btn_underline.setToolTip(t("leader.email_editor.tip_underline"))
        self.btn_color.setText(t("leader.email_editor.btn_color"))
        self.btn_color.setToolTip(t("leader.email_editor.tip_color"))
        self.btn_highlight.setText(t("leader.email_editor.btn_highlight"))
        self.btn_highlight.setToolTip(t("leader.email_editor.tip_highlight"))
        self.btn_clear_hl.setText(t("leader.email_editor.btn_clear_hl"))
        self.btn_clear_hl.setToolTip(t("leader.email_editor.tip_clear_hl"))
        self.btn_align_left.setText(t("leader.email_editor.btn_align_left"))
        self.btn_align_left.setToolTip(t("leader.email_editor.tip_align_left"))
        self.btn_align_center.setText(t("leader.email_editor.btn_align_center"))
        self.btn_align_center.setToolTip(t("leader.email_editor.tip_align_center"))
        self.btn_align_right.setText(t("leader.email_editor.btn_align_right"))
        self.btn_align_right.setToolTip(t("leader.email_editor.tip_align_right"))
        self.btn_bullet.setText(t("leader.email_editor.btn_bullet"))
        self.btn_bullet.setToolTip(t("leader.email_editor.tip_bullet"))
        self.btn_numbered.setText(t("leader.email_editor.btn_numbered"))
        self.btn_numbered.setToolTip(t("leader.email_editor.tip_numbered"))
        self.btn_table.setText(t("leader.email_editor.btn_table"))
        self.btn_table.setToolTip(t("leader.email_editor.tip_table"))
        self.btn_reset.setText(t("leader.email_editor.btn_reset_template"))
        self.btn_reset.setToolTip(t("leader.email_editor.tip_reset_template"))
        self.btn_expand.setText(
            t("leader.email_editor.btn_collapse") if self._is_expanded else t("leader.email_editor.btn_expand")
        )
        self.btn_expand.setToolTip(t("leader.email_editor.tip_expand"))
        self.btn_popup.setText(t("leader.email_editor.btn_popup"))
        self.btn_popup.setToolTip(t("leader.email_editor.tip_popup"))

    def _on_editor_text_changed(self) -> None:
        if not self._is_setting_html:
            self._user_modified = True
            self.content_changed.emit()

    def _on_font_family_changed(self, family: str) -> None:
        from PyQt6.QtGui import QTextCharFormat

        fmt = QTextCharFormat()
        fmt.setFontFamilies([family])
        self._merge_format(fmt)

    def _on_font_size_changed(self, size_str: str) -> None:
        from PyQt6.QtGui import QTextCharFormat

        try:
            pts = float(size_str)
            if pts > 0:
                fmt = QTextCharFormat()
                fmt.setFontPointSize(pts)
                self._merge_format(fmt)
        except ValueError:
            pass

    def _toggle_bold(self) -> None:
        from PyQt6.QtGui import QTextCharFormat

        cursor = self.editor.textCursor()
        is_bold = cursor.charFormat().fontWeight() > QFont.Weight.Normal
        fmt = QTextCharFormat()
        fmt.setFontWeight(QFont.Weight.Normal if is_bold else QFont.Weight.Bold)
        self._merge_format(fmt)

    def _toggle_italic(self) -> None:
        from PyQt6.QtGui import QTextCharFormat

        cursor = self.editor.textCursor()
        fmt = QTextCharFormat()
        fmt.setFontItalic(not cursor.charFormat().fontItalic())
        self._merge_format(fmt)

    def _toggle_underline(self) -> None:
        from PyQt6.QtGui import QTextCharFormat

        cursor = self.editor.textCursor()
        fmt = QTextCharFormat()
        fmt.setFontUnderline(not cursor.charFormat().fontUnderline())
        self._merge_format(fmt)

    def _choose_text_color(self) -> None:
        from PyQt6.QtGui import QTextCharFormat
        from PyQt6.QtWidgets import QColorDialog

        col = QColorDialog.getColor(QColor("#DC2626"), self)
        if col.isValid():
            fmt = QTextCharFormat()
            fmt.setForeground(col)
            self._merge_format(fmt)

    def _apply_yellow_highlight(self) -> None:
        from PyQt6.QtGui import QTextCharFormat

        fmt = QTextCharFormat()
        fmt.setBackground(QColor("#FFF176"))
        fmt.setForeground(QColor("#000000"))
        self._merge_format(fmt)

    def _clear_highlight(self) -> None:
        from PyQt6.QtGui import QTextCharFormat

        fmt = QTextCharFormat()
        fmt.clearBackground()
        self._merge_format(fmt)

    def _insert_bullet_list(self) -> None:
        from PyQt6.QtGui import QTextListFormat

        cursor = self.editor.textCursor()
        cursor.insertList(QTextListFormat.Style.ListDisc)
        self.editor.setFocus()

    def _insert_numbered_list(self) -> None:
        from PyQt6.QtGui import QTextListFormat

        cursor = self.editor.textCursor()
        cursor.insertList(QTextListFormat.Style.ListDecimal)
        self.editor.setFocus()

    def _insert_table(self) -> None:
        from PyQt6.QtGui import QTextTableFormat

        cursor = self.editor.textCursor()
        tf = QTextTableFormat()
        tf.setBorder(1.0)
        tf.setCellPadding(4.0)
        tf.setCellSpacing(0.0)
        cursor.insertTable(3, 3, tf)
        self.editor.setFocus()

    def _merge_format(self, fmt: Any) -> None:
        cursor = self.editor.textCursor()
        if not cursor.hasSelection():
            cursor.select(cursor.SelectionType.WordUnderCursor)
        cursor.mergeCharFormat(fmt)
        self.editor.mergeCurrentCharFormat(fmt)
        self.editor.setFocus()

    def setHtml(self, html: str, is_template: bool = True) -> None:
        self._is_setting_html = True
        try:
            if is_template:
                self._template_html = html
                self._user_modified = False
            self.editor.setHtml(html)
        finally:
            self._is_setting_html = False

    def toHtml(self) -> str:
        if not self._user_modified and self._template_html:
            return self._template_html
        return self.editor.toHtml()

    def toPlainText(self) -> str:
        return self.editor.toPlainText()

    def setPlainText(self, text: str) -> None:
        self._is_setting_html = True
        try:
            self.editor.setPlainText(text)
            self._user_modified = False
        finally:
            self._is_setting_html = False

    def setReadOnly(self, ro: bool) -> None:
        self.editor.setReadOnly(ro)
        self.toolbar_frame.setVisible(not ro)

    def isReadOnly(self) -> bool:
        return self.editor.isReadOnly()

    def is_user_modified(self) -> bool:
        return self._user_modified

    def reset_to_template(self) -> None:
        self._user_modified = False
        if callable(self._reset_callback):
            self._reset_callback()
        elif self._template_html:
            self.setHtml(self._template_html, is_template=True)


class EmailPreviewDialog(QDialog):
    """Dialog displaying editable rich-text HTML email preview with Send & Display triggers."""

    def __init__(
        self,
        preview: EmailPreview,
        mailer: OutlookMailer,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self.preview = preview
        self.mailer = mailer
        self._initial_html = preview.html_body
        self.setWindowFlags(
            self.windowFlags()
            | Qt.WindowType.WindowMaximizeButtonHint
            | Qt.WindowType.WindowMinimizeButtonHint
        )
        self.setWindowTitle(t("leader.email_dialog.title"))
        self._init_ui()
        self._is_compact = apply_smart_dialog_geometry(
            self,
            ideal_w=940,
            ideal_h=700,
            min_w=640,
            min_h=420,
            max_w_ratio=0.95,
            max_h_ratio=0.90,
            margin_bottom=20,
        )
        get_i18n().subscribe(self.retranslate_ui)

    def showEvent(self, event: Any) -> None:
        super().showEvent(event)
        ensure_window_fits_screen(self, margin_bottom=20)

    def _init_ui(self) -> None:
        layout = QVBoxLayout(self)

        self.meta_group = QGroupBox(t("leader.email_dialog.meta_group"))
        meta_layout = QVBoxLayout(self.meta_group)

        h_to = QHBoxLayout()
        self.lbl_to = QLabel(t("leader.email_dialog.lbl_to"))
        h_to.addWidget(self.lbl_to)
        self.edit_to = QLineEdit(self.preview.to_string)
        h_to.addWidget(self.edit_to)
        meta_layout.addLayout(h_to)

        h_cc = QHBoxLayout()
        self.lbl_cc = QLabel(t("leader.email_dialog.lbl_cc"))
        h_cc.addWidget(self.lbl_cc)
        self.edit_cc = QLineEdit(self.preview.cc_string)
        h_cc.addWidget(self.edit_cc)
        meta_layout.addLayout(h_cc)

        h_sub = QHBoxLayout()
        self.lbl_sub = QLabel(t("leader.email_dialog.lbl_subject"))
        h_sub.addWidget(self.lbl_sub)
        self.edit_sub = QLineEdit(self.preview.subject)
        h_sub.addWidget(self.edit_sub)
        meta_layout.addLayout(h_sub)

        att_text = ", ".join([p.name for p in self.preview.attachment_paths]) or t("leader.email_dialog.no_attachment")
        self.lbl_att = QLabel(t("leader.email_dialog.lbl_attachment", files=att_text))
        self.lbl_att.setStyleSheet("font-weight: bold; color: #1F497D;")
        meta_layout.addWidget(self.lbl_att)

        layout.addWidget(self.meta_group)

        self.lbl_body = QLabel(t("leader.email_dialog.lbl_body"))
        self.lbl_body.setStyleSheet("font-weight: bold;")
        layout.addWidget(self.lbl_body)

        self.browser = RichEmailEditorWidget(parent=self)
        self.browser.setHtml(self.preview.html_body, is_template=True)
        layout.addWidget(self.browser, stretch=1)

        btn_layout = QHBoxLayout()
        self.btn_display = QPushButton(t("leader.email_dialog.btn_display"))
        self.btn_display.setStyleSheet("background-color: #0078D4; color: white; font-weight: bold; padding: 6px 14px;")
        self.btn_display.clicked.connect(self._on_display_clicked)

        self.btn_send = QPushButton(t("leader.email_dialog.btn_send"))
        self.btn_send.setStyleSheet("background-color: #10B981; color: white; font-weight: bold; padding: 6px 14px;")
        self.btn_send.clicked.connect(self._on_send_clicked)

        self.btn_close = QPushButton(t("common.close"))
        self.btn_close.clicked.connect(self.reject)

        btn_layout.addWidget(self.btn_display)
        btn_layout.addWidget(self.btn_send)
        btn_layout.addStretch()
        btn_layout.addWidget(self.btn_close)

        layout.addLayout(btn_layout)

    def retranslate_ui(self) -> None:
        self.setWindowTitle(t("leader.email_dialog.title"))
        self.meta_group.setTitle(t("leader.email_dialog.meta_group"))
        self.lbl_to.setText(t("leader.email_dialog.lbl_to"))
        self.lbl_cc.setText(t("leader.email_dialog.lbl_cc"))
        self.lbl_sub.setText(t("leader.email_dialog.lbl_subject"))
        att_text = ", ".join([p.name for p in self.preview.attachment_paths]) or t("leader.email_dialog.no_attachment")
        self.lbl_att.setText(t("leader.email_dialog.lbl_attachment", files=att_text))
        self.lbl_body.setText(t("leader.email_dialog.lbl_body"))
        self.btn_display.setText(t("leader.email_dialog.btn_display"))
        self.btn_send.setText(t("leader.email_dialog.btn_send"))
        self.btn_close.setText(t("common.close"))

    def _sync_preview_fields(self) -> None:
        self.preview.recipients_to = [r.strip() for r in self.edit_to.text().split(";") if r.strip()]
        self.preview.recipients_cc = [c.strip() for c in self.edit_cc.text().split(";") if c.strip()]
        self.preview.subject = self.edit_sub.text().strip()
        if self.browser.is_user_modified():
            self.preview.html_body = self.browser.toHtml()

    def _unsubscribe_i18n(self) -> None:
        try:
            get_i18n().unsubscribe(self.retranslate_ui)
        except Exception:
            pass
        if hasattr(self, "browser") and hasattr(self.browser, "retranslate_ui"):
            try:
                get_i18n().unsubscribe(self.browser.retranslate_ui)
            except Exception:
                pass

    def done(self, result: int) -> None:
        self._unsubscribe_i18n()
        super().done(result)

    def reject(self) -> None:
        self._sync_preview_fields()
        super().reject()

    def closeEvent(self, event: Any) -> None:
        self._sync_preview_fields()
        self._unsubscribe_i18n()
        super().closeEvent(event)

    def _on_display_clicked(self) -> None:
        self._sync_preview_fields()
        success = self.mailer.preview_in_outlook(self.preview)
        if success:
            QMessageBox.information(self, t("leader.email_dialog.msg_outlook_title"), t("leader.email_dialog.msg_display_ok"))
            self.accept()
        else:
            QMessageBox.warning(
                self,
                t("leader.email_dialog.msg_outlook_err_title"),
                t("leader.email_dialog.msg_display_err"),
            )

    def _on_send_clicked(self) -> None:
        self._sync_preview_fields()
        success = self.mailer.send_via_outlook(self.preview)
        if success:
            QMessageBox.information(self, t("leader.email_dialog.msg_outlook_title"), t("leader.email_dialog.msg_send_ok"))
            self.accept()
        else:
            QMessageBox.warning(
                self,
                t("leader.email_dialog.msg_outlook_err_title"),
                t("leader.email_dialog.msg_send_err"),
            )
