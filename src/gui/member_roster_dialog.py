"""Dialog for Viewing, Adding, Editing, and Deleting Members in Shared SQLite Database.

Adheres to Data-Dense Enterprise Dashboard standard:
- Dual-theme aware (Light & Dark mode).
- Displays live LAN connection indicator.
- Table listing with instant search and department filtering.
- Complete form for adding, updating, and deleting team members.
"""

from __future__ import annotations

import re
from pathlib import Path
from typing import Any

from PyQt6.QtCore import QUrl, Qt, pyqtSignal
from PyQt6.QtGui import QColor, QDesktopServices, QFont
from PyQt6.QtWidgets import (
    QAbstractItemView,
    QCheckBox,
    QComboBox,
    QCompleter,
    QDialog,
    QFormLayout,
    QGroupBox,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QListWidget,
    QListWidgetItem,
    QMessageBox,
    QPushButton,
    QSplitter,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)

from src.core.member_database import MemberDatabaseManager, MemberRecord, get_member_database_manager
from src.gui.styles import (
    apply_smart_dialog_geometry,
    auto_fit_table_columns,
    ensure_window_fits_screen,
    get_theme_manager,
    setup_interactive_table,
)
from src.reporting.excel_generator import STANDARD_SUB_UNITS
from src.services.machine_dict_service import MachineDictService, get_machine_dict_service
from src.ui.i18n import get_i18n, sanitize_error_for_user, t


def normalize_machine_tokens(raw_text: str) -> str:
    """Normalize comma-separated machine model names preserving standard spaces.

    e.g. 'Virgo, Iris 2024, Sirius 2 (21ppm)' -> 'Virgo, Iris 2024, Sirius 2 (21ppm)'
    """
    if not raw_text:
        return ""
    tokens: list[str] = []
    seen: set[str] = set()
    for item in raw_text.split(","):
        cleaned = " ".join(item.strip().split())
        if cleaned and cleaned.lower() not in seen:
            tokens.append(cleaned)
            seen.add(cleaned.lower())
    return ", ".join(tokens)


class MultiTokenLineEdit(QLineEdit):
    """QLineEdit with comma-separated multi-token auto-completion."""

    def __init__(self, token_list: list[str], parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.token_list = token_list
        self._completer = QCompleter(token_list, self)
        self._completer.setCaseSensitivity(Qt.CaseSensitivity.CaseInsensitive)
        self._completer.setWidget(self)
        self._completer.activated.connect(self._insert_completion)

    def set_tokens(self, tokens: list[str]) -> None:
        self.token_list = tokens
        from PyQt6.QtCore import QStringListModel
        self._completer.setModel(QStringListModel(tokens, self._completer))

    def _insert_completion(self, completion: str) -> None:
        current_text = self.text()
        cursor_pos = self.cursorPosition()
        before_cursor = current_text[:cursor_pos]
        after_cursor = current_text[cursor_pos:]
        tokens_before = [t.strip() for t in before_cursor.split(",")]
        if tokens_before:
            tokens_before[-1] = completion.strip()
        else:
            tokens_before = [completion.strip()]
        new_before = ", ".join([t for t in tokens_before if t])
        if not new_before.endswith(", "):
            new_before += ", "
        new_text = new_before + after_cursor.lstrip()
        self.setText(new_text)
        self.setCursorPosition(len(new_before))

    def keyPressEvent(self, event) -> None:
        super().keyPressEvent(event)
        text = self.text()[:self.cursorPosition()]
        last_token = text.split(",")[-1].strip() if "," in text else text.strip()
        if len(last_token) >= 1:
            self._completer.setCompletionPrefix(last_token)
            cr = self.cursorRect()
            popup = self._completer.popup()
            if popup:
                cr.setWidth(popup.sizeHintForColumn(0) + popup.verticalScrollBar().sizeHint().width() + 40)
                self._completer.complete(cr)
        else:
            popup = self._completer.popup()
            if popup and popup.isVisible():
                popup.hide()


class SelectMachinesDialog(QDialog):
    """Multi-selection checklist dialog for machine models."""

    def __init__(self, available_models: list[str], current_models: list[str], parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle(t("member_roster.select_machines.title"))

        # Normalize and deduplicate available models
        cleaned_avail = []
        seen_avail = set()
        for m in available_models:
            c = re.sub(r"\s+", "", m.strip())
            if c and c.lower() not in seen_avail:
                cleaned_avail.append(c)
                seen_avail.add(c.lower())
        self.available_models = sorted(cleaned_avail, key=lambda s: s.lower())

        # Normalize selected models
        self.selected_models = {re.sub(r"\s+", "", m.strip()).lower() for m in current_models if m.strip()}
        self._init_ui()
        apply_smart_dialog_geometry(self, ideal_w=380, ideal_h=480, min_w=300, min_h=340)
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
        layout = QVBoxLayout(self)

        self.lbl_prompt = QLabel(t("member_roster.select_machines.prompt"))
        self.lbl_prompt.setFont(QFont("Calibri", 10, QFont.Weight.Bold))
        layout.addWidget(self.lbl_prompt)

        self.search_box = QLineEdit()
        self.search_box.setPlaceholderText(t("member_roster.select_machines.search_placeholder"))
        self.search_box.textChanged.connect(self._filter_list)
        layout.addWidget(self.search_box)

        self.list_widget = QListWidget()
        layout.addWidget(self.list_widget)

        for model in self.available_models:
            item = QListWidgetItem(model)
            item.setFlags(item.flags() | Qt.ItemFlag.ItemIsUserCheckable)
            clean_m = re.sub(r"\s+", "", model.strip()).lower()
            check_state = Qt.CheckState.Checked if clean_m in self.selected_models else Qt.CheckState.Unchecked
            item.setCheckState(check_state)
            self.list_widget.addItem(item)

        btn_bar = QHBoxLayout()
        self.btn_all = QPushButton(t("common.select_all"))
        self.btn_all.clicked.connect(self._select_all)
        self.btn_none = QPushButton(t("common.deselect_all"))
        self.btn_none.clicked.connect(self._deselect_all)
        btn_bar.addWidget(self.btn_all)
        btn_bar.addWidget(self.btn_none)
        btn_bar.addStretch()
        layout.addLayout(btn_bar)

        actions = QHBoxLayout()
        self.btn_ok = QPushButton(t("common.confirm"))
        self.btn_ok.setStyleSheet("background-color: #2563EB; color: white; font-weight: bold; padding: 6px 14px; border-radius: 4px;")
        self.btn_ok.clicked.connect(self.accept)
        self.btn_cancel = QPushButton(t("common.cancel"))
        self.btn_cancel.clicked.connect(self.reject)
        actions.addStretch()
        actions.addWidget(self.btn_ok)
        actions.addWidget(self.btn_cancel)
        layout.addLayout(actions)

    def retranslate_ui(self, _lang: str | None = None) -> None:
        self.setWindowTitle(t("member_roster.select_machines.title"))
        self.lbl_prompt.setText(t("member_roster.select_machines.prompt"))
        self.search_box.setPlaceholderText(t("member_roster.select_machines.search_placeholder"))
        self.btn_all.setText(t("common.select_all"))
        self.btn_none.setText(t("common.deselect_all"))
        self.btn_ok.setText(t("common.confirm"))
        self.btn_cancel.setText(t("common.cancel"))

    def _filter_list(self, text: str) -> None:
        kw = re.sub(r"\s+", "", text.strip()).lower()
        for i in range(self.list_widget.count()):
            item = self.list_widget.item(i)
            item_clean = re.sub(r"\s+", "", item.text().strip()).lower()
            item.setHidden(bool(kw and kw not in item_clean))

    def _select_all(self) -> None:
        for i in range(self.list_widget.count()):
            item = self.list_widget.item(i)
            if not item.isHidden():
                item.setCheckState(Qt.CheckState.Checked)

    def _deselect_all(self) -> None:
        for i in range(self.list_widget.count()):
            item = self.list_widget.item(i)
            if not item.isHidden():
                item.setCheckState(Qt.CheckState.Unchecked)

    def get_selected(self) -> list[str]:
        selected = []
        for i in range(self.list_widget.count()):
            item = self.list_widget.item(i)
            if item.checkState() == Qt.CheckState.Checked:
                selected.append(re.sub(r"\s+", "", item.text().strip()))
        return selected


class MemberRosterDialog(QDialog):
    """Modern enterprise management dialog for engineering roster in shared SQLite."""

    roster_changed = pyqtSignal()

    def __init__(
        self,
        parent: QWidget | None = None,
        base_dir: Path | None = None,
        remote_db_path: Path | str | None = None,
    ) -> None:
        super().__init__(parent)
        self.setWindowTitle(t("member_roster.title"))

        self.db_manager = get_member_database_manager(base_dir=base_dir, remote_db_path=remote_db_path)
        self.dict_service = get_machine_dict_service()
        self.known_models = self.dict_service.get_model_names()
        self.theme_mgr = get_theme_manager()
        self._selected_member: MemberRecord | None = None
        self._dirty_records: dict[str, MemberRecord] = {}
        self._is_rendering_table: bool = False
        self._is_populating_form: bool = False

        self._init_ui()
        self._apply_theme_styles()
        self._is_compact = apply_smart_dialog_geometry(
            self,
            ideal_w=1080,
            ideal_h=660,
            min_w=780,
            min_h=420,
            max_w_ratio=0.95,
            max_h_ratio=0.88,
            margin_bottom=20,
        )
        self._load_roster_data()
        get_i18n().subscribe(self.retranslate_ui)
        self.theme_mgr.theme_changed.connect(self._on_theme_changed)

    def showEvent(self, event: Any) -> None:
        """Ensure member roster dialog fits cleanly without taskbar overlap."""
        super().showEvent(event)
        ensure_window_fits_screen(self, margin_bottom=20)

    def _init_ui(self) -> None:
        main_layout = QVBoxLayout(self)
        main_layout.setContentsMargins(12, 12, 12, 12)
        main_layout.setSpacing(10)

        # ---------------------------------------------------------------------
        # 1. Top Bar: Header Title & Connection Status Pill
        # ---------------------------------------------------------------------
        top_bar = QHBoxLayout()
        self.title_lbl = QLabel(t("member_roster.header_title"))
        self.title_lbl.setFont(QFont("Calibri", 12, QFont.Weight.Bold))
        top_bar.addWidget(self.title_lbl)

        top_bar.addStretch()

        _, is_remote = self.db_manager.get_active_db_path()
        self.lbl_conn_status = QLabel()
        self._update_conn_status_badge(is_remote)
        top_bar.addWidget(self.lbl_conn_status)
        main_layout.addLayout(top_bar)

        # ---------------------------------------------------------------------
        # 2. Main Content Splitter (Left: Table + Filter, Right: Form)
        # ---------------------------------------------------------------------
        splitter = QSplitter(Qt.Orientation.Horizontal, self)

        # --- Left: Table & Filters ---
        left_widget = QWidget()
        left_layout = QVBoxLayout(left_widget)
        left_layout.setContentsMargins(0, 0, 4, 0)
        left_layout.setSpacing(8)

        # Filter bar
        filter_bar = QHBoxLayout()
        self.search_edit = QLineEdit()
        self.search_edit.setPlaceholderText(t("member_roster.search_placeholder"))
        self.search_edit.textChanged.connect(self._apply_filters)
        filter_bar.addWidget(self.search_edit, stretch=2)

        self.lbl_dept_filter = QLabel(t("member_roster.lbl_dept_filter"))
        filter_bar.addWidget(self.lbl_dept_filter)
        self.combo_dept_filter = QComboBox()
        self.combo_dept_filter.addItem(t("member_roster.dept_all"), "__ALL__")
        self.combo_dept_filter.addItems(self.db_manager.get_departments())
        self.combo_dept_filter.currentTextChanged.connect(self._apply_filters)
        filter_bar.addWidget(self.combo_dept_filter, stretch=1)

        self.lbl_model_filter = QLabel(t("member_roster.lbl_model_filter"))
        filter_bar.addWidget(self.lbl_model_filter)
        self.combo_model_filter = QComboBox()
        self.combo_model_filter.addItem(t("member_roster.model_all"), "__ALL__")
        self.combo_model_filter.currentTextChanged.connect(self._apply_filters)
        filter_bar.addWidget(self.combo_model_filter, stretch=1)

        self.chk_active_only = QCheckBox(t("member_roster.chk_active_only"))
        self.chk_active_only.setChecked(False)
        self.chk_active_only.toggled.connect(self._apply_filters)
        filter_bar.addWidget(self.chk_active_only)

        left_layout.addLayout(filter_bar)

        # Member table
        self.member_table = QTableWidget(0, 8)
        self.member_table.setHorizontalHeaderLabels([
            t("member_roster.col_stt"),
            t("member_roster.col_account_id"),
            t("member_roster.col_full_name"),
            t("member_roster.col_dept"),
            t("member_roster.col_sub_unit"),
            t("member_roster.col_machine"),
            t("member_roster.col_status"),
            t("member_roster.col_notes"),
        ])
        self.member_table.verticalHeader().setDefaultSectionSize(30)
        self.member_table.verticalHeader().setMinimumSectionSize(26)
        self.member_table.setShowGrid(True)
        self.member_table.setAlternatingRowColors(True)
        self.member_table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.member_table.setSelectionMode(QAbstractItemView.SelectionMode.ExtendedSelection)
        self.member_table.setEditTriggers(
            QAbstractItemView.EditTrigger.DoubleClicked
            | QAbstractItemView.EditTrigger.SelectedClicked
            | QAbstractItemView.EditTrigger.EditKeyPressed
        )

        setup_interactive_table(
            self.member_table,
            default_widths={0: 45, 1: 115, 2: 135, 3: 85, 4: 110, 5: 140, 6: 95, 7: 120},
            min_widths={0: 40, 1: 90, 2: 100, 3: 75, 4: 85, 5: 105, 6: 80, 7: 80},
            stretch_cols=[5, 7],
        )

        self.member_table.itemSelectionChanged.connect(self._on_table_selection_changed)
        self.member_table.itemChanged.connect(self._on_table_item_changed)
        left_layout.addWidget(self.member_table)
        splitter.addWidget(left_widget)

        # --- Right: Form Panel ---
        self.right_group = QGroupBox(t("member_roster.form_group_title"))
        right_layout = QVBoxLayout(self.right_group)
        right_layout.setSpacing(10)

        # Single Member Edit Widget
        self.single_form_widget = QWidget()
        single_form_layout = QVBoxLayout(self.single_form_widget)
        single_form_layout.setContentsMargins(0, 0, 0, 0)
        single_form_layout.setSpacing(8)

        form_layout = QFormLayout()
        form_layout.setSpacing(8)

        self.txt_account_id = QLineEdit()
        self.txt_account_id.setPlaceholderText(t("member_roster.placeholder_account_id"))
        self.lbl_form_account_id = QLabel(t("member_roster.lbl_account_id"))
        form_layout.addRow(self.lbl_form_account_id, self.txt_account_id)

        self.txt_full_name = QLineEdit()
        self.txt_full_name.setPlaceholderText(t("member_roster.placeholder_full_name"))
        self.lbl_form_full_name = QLabel(t("member_roster.lbl_full_name"))
        form_layout.addRow(self.lbl_form_full_name, self.txt_full_name)

        self.combo_dept = QComboBox()
        self.combo_dept.setEditable(True)
        depts = self.db_manager.get_departments()
        self.combo_dept.addItems(depts if depts else [t("member_roster.dept_co1"), t("member_roster.dept_co2"), t("member_roster.dept_co3")])
        self.lbl_form_dept = QLabel(t("member_roster.lbl_dept"))
        form_layout.addRow(self.lbl_form_dept, self.combo_dept)

        self.combo_sub_unit = QComboBox()
        self.combo_sub_unit.setEditable(True)
        self.combo_sub_unit.setInsertPolicy(QComboBox.InsertPolicy.NoInsert)
        if self.combo_sub_unit.lineEdit():
            self.combo_sub_unit.lineEdit().setPlaceholderText(t("member_roster.placeholder_sub_unit"))
        self.combo_sub_unit.addItem("")
        self.combo_sub_unit.addItems(STANDARD_SUB_UNITS)
        self.lbl_form_sub_unit = QLabel(t("member_roster.lbl_sub_unit"))
        form_layout.addRow(self.lbl_form_sub_unit, self.combo_sub_unit)

        machine_row = QHBoxLayout()
        self.txt_machine_names = MultiTokenLineEdit(self.known_models)
        self.txt_machine_names.setPlaceholderText(t("member_roster.placeholder_machine"))
        machine_row.addWidget(self.txt_machine_names, stretch=1)

        self.btn_pick_machines = QPushButton(t("member_roster.btn_pick_machines"))
        self.btn_pick_machines.setToolTip(t("member_roster.tooltip_pick_machines"))
        self.btn_pick_machines.clicked.connect(self._open_machine_selector)
        machine_row.addWidget(self.btn_pick_machines)

        self.lbl_form_machine = QLabel(t("member_roster.lbl_machine"))
        form_layout.addRow(self.lbl_form_machine, machine_row)

        self.chk_is_active = QCheckBox(t("member_roster.chk_is_active"))
        self.chk_is_active.setChecked(True)
        self.lbl_form_status = QLabel(t("member_roster.lbl_status"))
        form_layout.addRow(self.lbl_form_status, self.chk_is_active)

        self.txt_notes = QLineEdit()
        self.txt_notes.setPlaceholderText(t("member_roster.placeholder_notes"))
        self.lbl_form_notes = QLabel(t("member_roster.lbl_notes"))
        form_layout.addRow(self.lbl_form_notes, self.txt_notes)

        # Real-time synchronization from form inputs to staged memory and table
        self.txt_full_name.textChanged.connect(self._on_form_field_edited)
        self.combo_dept.currentTextChanged.connect(self._on_form_field_edited)
        self.combo_sub_unit.currentTextChanged.connect(self._on_form_field_edited)
        self.txt_machine_names.textChanged.connect(self._on_form_field_edited)
        self.chk_is_active.stateChanged.connect(self._on_form_field_edited)
        self.txt_notes.textChanged.connect(self._on_form_field_edited)

        single_form_layout.addLayout(form_layout)
        single_form_layout.addSpacing(6)

        # Action buttons
        self.btn_add = QPushButton(t("member_roster.btn_add"))
        self.btn_add.setIcon(self.theme_mgr.get_styled_icon("user-check", color="#FFFFFF"))
        self.btn_add.setStyleSheet(
            "background-color: #2563EB; color: white; font-weight: bold; padding: 6px 12px; border-radius: 4px;"
        )
        self.btn_add.clicked.connect(self._on_add_member)
        single_form_layout.addWidget(self.btn_add)

        self.btn_update = QPushButton(t("member_roster.btn_update"))
        self.btn_update.setIcon(self.theme_mgr.get_styled_icon("save", color="#FFFFFF"))
        self.btn_update.setStyleSheet(
            "background-color: #059669; color: white; font-weight: bold; padding: 6px 12px; border-radius: 4px;"
        )
        self.btn_update.clicked.connect(self._on_update_member)
        single_form_layout.addWidget(self.btn_update)

        self.btn_delete = QPushButton(t("member_roster.btn_delete"))
        self.btn_delete.setIcon(self.theme_mgr.get_styled_icon("trash-2", color="#FFFFFF"))
        self.btn_delete.setStyleSheet(
            "background-color: #DC2626; color: white; font-weight: bold; padding: 6px 12px; border-radius: 4px;"
        )
        self.btn_delete.clicked.connect(self._on_delete_member)
        single_form_layout.addWidget(self.btn_delete)

        self.btn_clear_form = QPushButton(t("member_roster.btn_clear_form"))
        self.btn_clear_form.setIcon(self.theme_mgr.get_styled_icon("rotate-ccw"))
        self.btn_clear_form.clicked.connect(self._clear_form)
        single_form_layout.addWidget(self.btn_clear_form)

        right_layout.addWidget(self.single_form_widget)

        # Batch Multi-Row Edit Widget
        self.batch_form_widget = QWidget()
        self.batch_form_widget.setVisible(False)
        batch_layout = QVBoxLayout(self.batch_form_widget)
        batch_layout.setContentsMargins(0, 0, 0, 0)
        batch_layout.setSpacing(8)

        self.lbl_batch_info = QLabel()
        self.lbl_batch_info.setWordWrap(True)
        self.lbl_batch_info.setStyleSheet("font-weight: bold; color: #2563EB;")
        batch_layout.addWidget(self.lbl_batch_info)

        batch_form = QFormLayout()
        batch_form.setSpacing(8)

        self.combo_batch_dept = QComboBox()
        self.combo_batch_dept.addItem(t("member_roster.batch_no_change"), "__NO_CHANGE__")
        self.combo_batch_dept.addItems(depts if depts else [t("member_roster.dept_co1"), t("member_roster.dept_co2"), t("member_roster.dept_co3")])
        batch_form.addRow(t("member_roster.lbl_dept"), self.combo_batch_dept)

        self.combo_batch_subunit = QComboBox()
        self.combo_batch_subunit.addItem(t("member_roster.batch_no_change"), "__NO_CHANGE__")
        self.combo_batch_subunit.addItems(STANDARD_SUB_UNITS)
        batch_form.addRow(t("member_roster.lbl_sub_unit"), self.combo_batch_subunit)

        batch_mach_row = QHBoxLayout()
        self.txt_batch_machines = MultiTokenLineEdit(self.known_models)
        self.txt_batch_machines.setPlaceholderText(t("member_roster.placeholder_machine"))
        batch_mach_row.addWidget(self.txt_batch_machines, stretch=1)
        self.btn_batch_pick_machines = QPushButton(t("member_roster.btn_pick_machines"))
        self.btn_batch_pick_machines.clicked.connect(self._open_batch_machine_selector)
        batch_mach_row.addWidget(self.btn_batch_pick_machines)
        batch_form.addRow(t("member_roster.lbl_machine"), batch_mach_row)

        self.chk_batch_append_machine = QCheckBox(t("member_roster.batch_append_machine"))
        self.chk_batch_append_machine.setChecked(True)
        batch_form.addRow("", self.chk_batch_append_machine)

        self.combo_batch_status = QComboBox()
        self.combo_batch_status.addItem(t("member_roster.batch_no_change"), "__NO_CHANGE__")
        self.combo_batch_status.addItem(t("member_roster.status_active"), "ACTIVE")
        self.combo_batch_status.addItem(t("member_roster.status_inactive"), "INACTIVE")
        batch_form.addRow(t("member_roster.lbl_status"), self.combo_batch_status)

        self.txt_batch_notes = QLineEdit()
        self.txt_batch_notes.setPlaceholderText(t("member_roster.ph_batch_notes"))
        batch_form.addRow(t("member_roster.lbl_notes"), self.txt_batch_notes)

        batch_layout.addLayout(batch_form)

        self.btn_batch_apply = QPushButton(t("member_roster.btn_batch_apply"))
        self.btn_batch_apply.setIcon(self.theme_mgr.get_styled_icon("check-circle", color="#FFFFFF"))
        self.btn_batch_apply.setStyleSheet(
            "background-color: #2563EB; color: white; font-weight: bold; padding: 7px 14px; border-radius: 4px;"
        )
        self.btn_batch_apply.clicked.connect(self._on_batch_apply_clicked)
        batch_layout.addWidget(self.btn_batch_apply)

        self.btn_batch_cancel = QPushButton(t("member_roster.btn_batch_cancel"))
        self.btn_batch_cancel.setIcon(self.theme_mgr.get_styled_icon("x-circle"))
        self.btn_batch_cancel.clicked.connect(lambda: self.member_table.clearSelection())
        batch_layout.addWidget(self.btn_batch_cancel)

        right_layout.addWidget(self.batch_form_widget)

        # Batch Save All Changes Button
        right_layout.addSpacing(6)
        self.btn_save_all = QPushButton(t("member_roster.btn_save_all", count=0))
        self.btn_save_all.setIcon(self.theme_mgr.get_styled_icon("save", color="#FFFFFF"))
        self.btn_save_all.setStyleSheet(
            "background-color: #059669; color: white; font-weight: bold; font-size: 11px; padding: 7px 12px; border-radius: 4px;"
        )
        self.btn_save_all.setEnabled(False)
        self.btn_save_all.clicked.connect(self._on_save_all_clicked)
        right_layout.addWidget(self.btn_save_all)

        right_layout.addStretch()
        splitter.addWidget(self.right_group)

        splitter.setStretchFactor(0, 5)
        splitter.setStretchFactor(1, 2)
        splitter.setSizes([680, 360])
        main_layout.addWidget(splitter)

        # ---------------------------------------------------------------------
        # 3. Bottom Action Bar
        # ---------------------------------------------------------------------
        bottom_bar = QHBoxLayout()

        self.btn_sync = QPushButton(t("member_roster.btn_sync"))
        self.btn_sync.setIcon(self.theme_mgr.get_styled_icon("refresh"))
        self.btn_sync.clicked.connect(self._load_roster_data)
        bottom_bar.addWidget(self.btn_sync)

        self.btn_save_all_bottom = QPushButton(t("member_roster.btn_save_all", count=0))
        self.btn_save_all_bottom.setIcon(self.theme_mgr.get_styled_icon("save", color="#FFFFFF"))
        self.btn_save_all_bottom.setStyleSheet(
            "background-color: #059669; color: white; font-weight: bold; padding: 6px 14px; border-radius: 4px;"
        )
        self.btn_save_all_bottom.setEnabled(False)
        self.btn_save_all_bottom.clicked.connect(self._on_save_all_clicked)
        bottom_bar.addWidget(self.btn_save_all_bottom)

        self.btn_import_excel = QPushButton(t("member_roster.btn_import_excel"))
        self.btn_import_excel.setIcon(self.theme_mgr.get_styled_icon("file-spreadsheet"))
        self.btn_import_excel.setToolTip(t("member_roster.tooltip_import_excel"))
        self.btn_import_excel.clicked.connect(self._on_import_excel_clicked)
        bottom_bar.addWidget(self.btn_import_excel)

        self.btn_export_excel = QPushButton(t("member_roster.btn_export_excel"))
        self.btn_export_excel.setIcon(self.theme_mgr.get_styled_icon("download"))
        self.btn_export_excel.setToolTip(t("member_roster.tooltip_export_excel"))
        self.btn_export_excel.clicked.connect(self._on_export_excel_clicked)
        bottom_bar.addWidget(self.btn_export_excel)

        self.btn_open_excel = QPushButton(t("member_roster.btn_open_excel"))
        self.btn_open_excel.setIcon(self.theme_mgr.get_styled_icon("folder"))
        self.btn_open_excel.setToolTip(t("member_roster.tooltip_open_excel"))
        self.btn_open_excel.clicked.connect(self._on_open_excel_clicked)
        bottom_bar.addWidget(self.btn_open_excel)

        self.lbl_stats = QLabel(t("member_roster.stats_total", count=0))
        bottom_bar.addWidget(self.lbl_stats)

        bottom_bar.addStretch()

        self.btn_close = QPushButton(t("common.close"))
        self.btn_close.setMinimumWidth(90)
        self.btn_close.clicked.connect(self.accept)
        bottom_bar.addWidget(self.btn_close)

        main_layout.addLayout(bottom_bar)

    def retranslate_ui(self, _lang: str | None = None) -> None:
        self.setWindowTitle(t("member_roster.title"))
        self.title_lbl.setText(t("member_roster.header_title"))
        self.search_edit.setPlaceholderText(t("member_roster.search_placeholder"))
        self.lbl_dept_filter.setText(t("member_roster.lbl_dept_filter"))
        if self.combo_dept_filter.count() > 0:
            self.combo_dept_filter.setItemText(0, t("member_roster.dept_all"))
        self.chk_active_only.setText(t("member_roster.chk_active_only"))
        self.member_table.setHorizontalHeaderLabels([
            t("member_roster.col_stt"),
            t("member_roster.col_account_id"),
            t("member_roster.col_full_name"),
            t("member_roster.col_dept"),
            t("member_roster.col_sub_unit"),
            t("member_roster.col_machine"),
            t("member_roster.col_status"),
            t("member_roster.col_notes"),
        ])
        self.right_group.setTitle(t("member_roster.form_group_title"))
        self.lbl_form_account_id.setText(t("member_roster.lbl_account_id"))
        self.txt_account_id.setPlaceholderText(t("member_roster.placeholder_account_id"))
        self.lbl_form_full_name.setText(t("member_roster.lbl_full_name"))
        self.txt_full_name.setPlaceholderText(t("member_roster.placeholder_full_name"))
        self.lbl_form_dept.setText(t("member_roster.lbl_dept"))
        self.lbl_form_sub_unit.setText(t("member_roster.lbl_sub_unit"))
        if self.combo_sub_unit.lineEdit():
            self.combo_sub_unit.lineEdit().setPlaceholderText(t("member_roster.placeholder_sub_unit"))
        self.lbl_form_machine.setText(t("member_roster.lbl_machine"))
        self.txt_machine_names.setPlaceholderText(t("member_roster.placeholder_machine"))
        self.btn_pick_machines.setText(t("member_roster.btn_pick_machines"))
        self.btn_pick_machines.setToolTip(t("member_roster.tooltip_pick_machines"))
        self.lbl_form_status.setText(t("member_roster.lbl_status"))
        self.chk_is_active.setText(t("member_roster.chk_is_active"))
        self.lbl_form_notes.setText(t("member_roster.lbl_notes"))
        self.txt_notes.setPlaceholderText(t("member_roster.placeholder_notes"))
        self.btn_add.setText(t("member_roster.btn_add"))
        self.btn_update.setText(t("member_roster.btn_update"))
        self.btn_delete.setText(t("member_roster.btn_delete"))
        self.btn_clear_form.setText(t("member_roster.btn_clear_form"))
        self.btn_sync.setText(t("member_roster.btn_sync"))
        self.btn_import_excel.setText(t("member_roster.btn_import_excel"))
        self.btn_import_excel.setToolTip(t("member_roster.tooltip_import_excel"))
        self.btn_export_excel.setText(t("member_roster.btn_export_excel"))
        self.btn_export_excel.setToolTip(t("member_roster.tooltip_export_excel"))
        self.btn_open_excel.setText(t("member_roster.btn_open_excel"))
        self.btn_open_excel.setToolTip(t("member_roster.tooltip_open_excel"))
        self.btn_close.setText(t("common.close"))
        self.lbl_model_filter.setText(t("member_roster.lbl_model_filter"))
        if self.combo_model_filter.count() > 0:
            self.combo_model_filter.setItemText(0, t("member_roster.model_all"))
        self.txt_batch_notes.setPlaceholderText(t("member_roster.ph_batch_notes"))
        self.btn_batch_cancel.setText(t("member_roster.btn_batch_cancel"))
        self._update_save_all_btn()
        self._load_roster_data()

    def _open_machine_selector(self) -> None:
        """Open modal dialog to check/select multiple machine models."""
        current_text = self.txt_machine_names.text()
        current_tokens = [" ".join(t.strip().split()) for t in current_text.split(",") if t.strip()]
        if not self.known_models:
            self.known_models = self.dict_service.get_model_names()
        dlg = SelectMachinesDialog(self.known_models, current_tokens, self)
        try:
            if dlg.exec() == QDialog.DialogCode.Accepted:
                selected = dlg.get_selected()
                self.txt_machine_names.setText(normalize_machine_tokens(", ".join(selected)))
        finally:
            dlg.deleteLater()

    def _open_batch_machine_selector(self) -> None:
        """Open modal dialog to check/select multiple machine models for batch update."""
        current_text = self.txt_batch_machines.text()
        current_tokens = [" ".join(t.strip().split()) for t in current_text.split(",") if t.strip()]
        if not self.known_models:
            self.known_models = self.dict_service.get_model_names()
        dlg = SelectMachinesDialog(self.known_models, current_tokens, self)
        try:
            if dlg.exec() == QDialog.DialogCode.Accepted:
                selected = dlg.get_selected()
                self.txt_batch_machines.setText(normalize_machine_tokens(", ".join(selected)))
        finally:
            dlg.deleteLater()

    def _reload_departments(self) -> None:
        """Reload department lists in filter combo and form combo from database."""
        depts = self.db_manager.get_departments()
        curr_filter = self.combo_dept_filter.currentText()
        curr_idx = self.combo_dept_filter.currentIndex()
        self.combo_dept_filter.blockSignals(True)
        self.combo_dept_filter.clear()
        self.combo_dept_filter.addItem(t("member_roster.dept_all"), "__ALL__")
        self.combo_dept_filter.addItems(depts)
        idx = self.combo_dept_filter.findText(curr_filter)
        if idx >= 0:
            self.combo_dept_filter.setCurrentIndex(idx)
        elif curr_idx == 0:
            self.combo_dept_filter.setCurrentIndex(0)
        self.combo_dept_filter.blockSignals(False)

        curr_form_dept = self.combo_dept.currentText()
        self.combo_dept.blockSignals(True)
        self.combo_dept.clear()
        self.combo_dept.addItems(depts if depts else [t("member_roster.dept_co1"), t("member_roster.dept_co2"), t("member_roster.dept_co3")])
        if curr_form_dept:
            self.combo_dept.setEditText(curr_form_dept)
        self.combo_dept.blockSignals(False)

        if hasattr(self, "combo_batch_dept"):
            curr_b_dept = self.combo_batch_dept.currentText()
            self.combo_batch_dept.blockSignals(True)
            self.combo_batch_dept.clear()
            self.combo_batch_dept.addItem(t("member_roster.batch_no_change"), "__NO_CHANGE__")
            self.combo_batch_dept.addItems(depts if depts else [t("member_roster.dept_co1"), t("member_roster.dept_co2"), t("member_roster.dept_co3")])
            b_idx = self.combo_batch_dept.findText(curr_b_dept)
            if b_idx >= 0:
                self.combo_batch_dept.setCurrentIndex(b_idx)
            else:
                self.combo_batch_dept.setCurrentIndex(0)
            self.combo_batch_dept.blockSignals(False)

    def _reload_models_filter(self) -> None:
        """Reload unique machine models into combo_model_filter."""
        curr_text = self.combo_model_filter.currentText()
        models_set: set[str] = set()
        for m_name in self.known_models:
            if m_name and m_name.strip():
                models_set.add(m_name.strip())
        for r in getattr(self, "_all_records", []):
            raw_mach = getattr(r, "machine_names", "") or ""
            for tok in raw_mach.split(","):
                c = tok.strip()
                if c and not c.startswith("("):
                    models_set.add(c)
        sorted_models = sorted(models_set, key=lambda s: s.lower())

        self.combo_model_filter.blockSignals(True)
        self.combo_model_filter.clear()
        self.combo_model_filter.addItem(t("member_roster.model_all"), "__ALL__")
        self.combo_model_filter.addItems(sorted_models)
        idx = self.combo_model_filter.findText(curr_text)
        if idx >= 0:
            self.combo_model_filter.setCurrentIndex(idx)
        else:
            self.combo_model_filter.setCurrentIndex(0)
        self.combo_model_filter.blockSignals(False)

    def _on_import_excel_clicked(self) -> None:
        """Import roster data from Danhsachthanhvien.xlsx / .xlsm."""
        path = self.db_manager.get_member_excel_path()
        if not path.exists():
            QMessageBox.warning(
                self,
                t("msg.error.file_not_found_title"),
                t("msg.error.member_excel_not_found", path=path),
            )
            return

        total, updated, msg = self.db_manager.import_from_excel(path, clean_legacy_seeds=True)
        if total > 0:
            QMessageBox.information(self, t("msg.info.import_success_title"), msg)
            self._load_roster_data()
            self.roster_changed.emit()
        else:
            QMessageBox.warning(self, t("member_roster.msg_import_result_title"), msg)

    def _on_export_excel_clicked(self) -> None:
        """Export current roster in DB to Danhsachthanhvien.xlsx / .xlsm."""
        path = self.db_manager.get_member_excel_path()
        confirm = QMessageBox.question(
            self,
            t("msg.confirm.export_member_excel_title"),
            t("msg.confirm.export_member_excel_body", path=path),
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            QMessageBox.StandardButton.No,
        )
        if confirm != QMessageBox.StandardButton.Yes:
            return

        ok, msg = self.db_manager.export_to_excel(path)
        if ok:
            QMessageBox.information(self, t("msg.info.save_success_title"), msg)
        else:
            QMessageBox.warning(self, t("msg.error.write_file_title"), msg)

    def _on_open_excel_clicked(self) -> None:
        """Open Danhsachthanhvien.xlsm in default system application."""
        import os
        path = self.db_manager.get_member_excel_path()
        if not path.exists():
            QMessageBox.warning(
                self,
                t("msg.error.file_not_found_title"),
                t("msg.error.file_not_exist_body", path=path),
            )
            return
        try:
            os.startfile(str(path))
        except Exception as err:
            if not QDesktopServices.openUrl(QUrl.fromLocalFile(str(path))):
                QMessageBox.warning(
                    self,
                    t("msg.error.open_file_title"),
                    t("msg.error.open_file_body", error=sanitize_error_for_user(err)),
                )

    def _update_conn_status_badge(self, is_remote: bool) -> None:
        is_dark = self.theme_mgr.is_dark()
        if is_remote:
            self.lbl_conn_status.setText(t("member_roster.conn_remote"))
            bg = "#064E3B" if is_dark else "#DCFCE7"
            fg = "#6EE7B7" if is_dark else "#15803D"
            bd = "#059669" if is_dark else "#86EFAC"
            self.lbl_conn_status.setStyleSheet(
                f"background-color: {bg}; color: {fg}; font-weight: bold; padding: 4px 10px; border-radius: 4px; border: 1px solid {bd};"
            )
        else:
            self.lbl_conn_status.setText(t("member_roster.conn_local"))
            bg = "#451A03" if is_dark else "#FEF3C7"
            fg = "#FCD34D" if is_dark else "#B45309"
            bd = "#D97706" if is_dark else "#FCD34D"
            self.lbl_conn_status.setStyleSheet(
                f"background-color: {bg}; color: {fg}; font-weight: bold; padding: 4px 10px; border-radius: 4px; border: 1px solid {bd};"
            )

    def _apply_theme_styles(self) -> None:
        is_dark = self.theme_mgr.is_dark()
        muted_fg = "#94A3B8" if is_dark else "#64748B"
        self.lbl_stats.setStyleSheet(f"color: {muted_fg}; font-weight: 500;")
        _, is_remote = self.db_manager.get_active_db_path()
        self._update_conn_status_badge(is_remote)
        self.btn_add.setIcon(self.theme_mgr.get_styled_icon("user-check", color="#FFFFFF"))
        self.btn_update.setIcon(self.theme_mgr.get_styled_icon("save", color="#FFFFFF"))
        self.btn_delete.setIcon(self.theme_mgr.get_styled_icon("trash-2", color="#FFFFFF"))
        self.btn_clear_form.setIcon(self.theme_mgr.get_styled_icon("rotate-ccw"))
        self.btn_sync.setIcon(self.theme_mgr.get_styled_icon("refresh"))
        if hasattr(self, "btn_save_all"):
            self.btn_save_all.setIcon(self.theme_mgr.get_styled_icon("save", color="#FFFFFF"))
        if hasattr(self, "btn_save_all_bottom"):
            self.btn_save_all_bottom.setIcon(self.theme_mgr.get_styled_icon("save", color="#FFFFFF"))
        if hasattr(self, "btn_batch_apply"):
            self.btn_batch_apply.setIcon(self.theme_mgr.get_styled_icon("check-circle", color="#FFFFFF"))
        self.btn_import_excel.setIcon(self.theme_mgr.get_styled_icon("file-spreadsheet"))
        self.btn_export_excel.setIcon(self.theme_mgr.get_styled_icon("download"))
        self.btn_open_excel.setIcon(self.theme_mgr.get_styled_icon("folder"))

    def _on_theme_changed(self, _mode: str) -> None:
        self._apply_theme_styles()
        self._apply_filters()

    def _load_roster_data(self) -> None:
        """Fetch records from SQLite and render onto table."""
        self._all_records = self.db_manager.get_members()
        self._reload_departments()
        self._reload_models_filter()
        self._apply_filters()

        # Update connection badge
        _, is_remote = self.db_manager.get_active_db_path()
        self._update_conn_status_badge(is_remote)

    @staticmethod
    def _member_matches_model_filter(raw_machine_names: str, model_filter: str) -> bool:
        """Check if comma-separated machine names match a model filter."""
        if not raw_machine_names or not raw_machine_names.strip():
            return False
        tokens = [re.sub(r"\s+", "", t.strip()).lower() for t in raw_machine_names.split(",") if t.strip()]
        if any(t in ("(tấtcả)", "(tấtcảmodel)", "tấtcả", "all") for t in tokens):
            return True
        clean_target = re.sub(r"\s+", "", model_filter.strip()).lower()
        return any(clean_target == t or clean_target in t or t in clean_target for t in tokens)

    def _apply_filters(self) -> None:
        """Filter table rows by search keyword, department, model, and active status."""
        search_kw = self.search_edit.text().strip().lower()
        dept = self.combo_dept_filter.currentText()
        dept_data = self.combo_dept_filter.currentData()
        active_only = self.chk_active_only.isChecked()
        is_all_dept = (dept_data == "__ALL__") or (dept == t("member_roster.dept_all")) or (dept == "Tất cả")

        model_data = self.combo_model_filter.currentData() if hasattr(self, "combo_model_filter") else "__ALL__"
        model_text = self.combo_model_filter.currentText().strip() if hasattr(self, "combo_model_filter") else ""
        is_all_model = (model_data == "__ALL__") or (model_text in ("Tất cả", "(Tất cả)", t("member_roster.model_all")))

        filtered: list[MemberRecord] = []
        for m in getattr(self, "_all_records", []):
            if dept and not is_all_dept and m.department != dept:
                continue
            if not is_all_model and model_text:
                raw_m = getattr(m, "machine_names", "") or ""
                if not self._member_matches_model_filter(raw_m, model_text):
                    continue
            if active_only and not m.is_active:
                continue
            if search_kw:
                match_id = search_kw in m.account_id.lower()
                match_name = search_kw in m.full_name.lower()
                match_dept = search_kw in m.department.lower()
                match_mach = search_kw in (getattr(m, "machine_names", "") or "").lower()
                if not (match_id or match_name or match_dept or match_mach):
                    continue
            filtered.append(m)

        self._render_table_rows(filtered)

    def _highlight_dirty_row(self, row: int) -> None:
        """Visually highlight a table row with pending unsaved edits."""
        is_dark = self.theme_mgr.is_dark()
        bg_color = QColor("#451A03") if is_dark else QColor("#FEF3C7")
        fg_color = QColor("#FDE68A") if is_dark else QColor("#92400E")
        for c in range(self.member_table.columnCount()):
            it = self.member_table.item(row, c)
            if it:
                it.setBackground(bg_color)
                if c == 1:
                    it.setForeground(fg_color)

    def _unhighlight_dirty_row(self, row: int) -> None:
        """Clear dirty highlight on a table row, restoring theme styling."""
        for c in range(self.member_table.columnCount()):
            it = self.member_table.item(row, c)
            if it:
                it.setData(Qt.ItemDataRole.BackgroundRole, None)
                if c == 1:
                    it.setData(Qt.ItemDataRole.ForegroundRole, None)

    def _find_row_by_account_id(self, account_id: str) -> int:
        """Find the row index in member_table corresponding to an account ID."""
        target = account_id.strip()
        for r in range(self.member_table.rowCount()):
            it = self.member_table.item(r, 1)
            if it and it.text().strip() == target:
                return r
        return -1

    def _sync_staged_record_to_table_row(self, row: int, rec: MemberRecord) -> None:
        """Update table cells for a record without triggering table item changed events."""
        self._is_rendering_table = True
        try:
            it_name = self.member_table.item(row, 2)
            if it_name:
                it_name.setText(rec.full_name)

            it_dept = self.member_table.item(row, 3)
            if it_dept:
                it_dept.setText(rec.department)

            it_unit = self.member_table.item(row, 4)
            if it_unit:
                it_unit.setText(rec.default_sub_unit)

            it_mach = self.member_table.item(row, 5)
            if it_mach:
                it_mach.setText(getattr(rec, "machine_names", "") or "")

            it_status = self.member_table.item(row, 6)
            if it_status:
                status_str = t("member_roster.status_active") if rec.is_active else t("member_roster.status_inactive")
                it_status.setText(status_str)
                if rec.is_active:
                    active_fg = "#34D399" if self.theme_mgr.is_dark() else "#15803D"
                    it_status.setForeground(QColor(active_fg))
                else:
                    it_status.setForeground(QColor("#94A3B8"))

            it_notes = self.member_table.item(row, 7)
            if it_notes:
                it_notes.setText(rec.notes)
        finally:
            self._is_rendering_table = False

    def _on_form_field_edited(self) -> None:
        """Auto-stage single form field edits in real time and reflect immediately on the table."""
        if getattr(self, "_is_populating_form", False):
            return
        if not self._selected_member:
            return

        acc_id = self._selected_member.account_id
        orig = next((m for m in getattr(self, "_all_records", []) if m.account_id == acc_id), None)
        if not orig:
            return

        f_name = self.txt_full_name.text().strip() or acc_id
        dept = self.combo_dept.currentText().strip()
        unit = self.combo_sub_unit.currentText().strip()
        mach = normalize_machine_tokens(self.txt_machine_names.text())
        act = self.chk_is_active.isChecked()
        notes = self.txt_notes.text().strip()

        orig_mach = normalize_machine_tokens(getattr(orig, "machine_names", "") or "")
        is_changed = (
            f_name != orig.full_name
            or dept != orig.department
            or unit != orig.default_sub_unit
            or mach != orig_mach
            or act != orig.is_active
            or notes != orig.notes
        )

        row = self._find_row_by_account_id(acc_id)

        if is_changed:
            staged = MemberRecord(
                id=self._selected_member.id,
                account_id=acc_id,
                full_name=f_name,
                department=dept,
                default_sub_unit=unit,
                machine_names=mach,
                is_active=act,
                notes=notes,
            )
            self._dirty_records[acc_id] = staged
            if row >= 0:
                self._sync_staged_record_to_table_row(row, staged)
                self._highlight_dirty_row(row)
        else:
            if acc_id in self._dirty_records:
                del self._dirty_records[acc_id]
            if row >= 0:
                self._sync_staged_record_to_table_row(row, orig)
                self._unhighlight_dirty_row(row)

        self._update_save_all_btn()

    def _update_save_all_btn(self) -> None:
        """Update counter and enabled state on save all buttons."""
        cnt = len(self._dirty_records)
        text = t("member_roster.btn_save_all", count=cnt)
        if hasattr(self, "btn_save_all"):
            self.btn_save_all.setText(text)
            self.btn_save_all.setEnabled(cnt > 0)
        if hasattr(self, "btn_save_all_bottom"):
            self.btn_save_all_bottom.setText(text)
            self.btn_save_all_bottom.setEnabled(cnt > 0)

    def _render_table_rows(self, records: list[MemberRecord]) -> None:
        """Display records in table with editable cells and dirty highlighting."""
        self._is_rendering_table = True
        try:
            self.member_table.setRowCount(0)
            self.lbl_stats.setText(
                t("member_roster.stats_filtered", shown=len(records), total=len(getattr(self, "_all_records", [])))
            )

            for idx, rec in enumerate(records):
                r = self.member_table.rowCount()
                self.member_table.insertRow(r)

                is_dirty = rec.account_id in self._dirty_records
                active_rec = self._dirty_records[rec.account_id] if is_dirty else rec

                # STT
                item_stt = QTableWidgetItem(str(idx + 1))
                item_stt.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
                self.member_table.setItem(r, 0, item_stt)

                # Account ID
                item_id = QTableWidgetItem(active_rec.account_id)
                item_id.setFont(QFont("Calibri", 10, QFont.Weight.Bold))
                self.member_table.setItem(r, 1, item_id)

                # Full Name
                self.member_table.setItem(r, 2, QTableWidgetItem(active_rec.full_name))

                # Department
                item_dept = QTableWidgetItem(active_rec.department)
                item_dept.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
                self.member_table.setItem(r, 3, item_dept)

                # Default Sub-unit
                item_unit = QTableWidgetItem(active_rec.default_sub_unit)
                item_unit.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
                self.member_table.setItem(r, 4, item_unit)

                # Machine models
                item_mach = QTableWidgetItem(getattr(active_rec, "machine_names", "") or "")
                self.member_table.setItem(r, 5, item_mach)

                # Active status
                status_str = t("member_roster.status_active") if active_rec.is_active else t("member_roster.status_inactive")
                item_status = QTableWidgetItem(status_str)
                item_status.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
                if active_rec.is_active:
                    active_fg = "#34D399" if self.theme_mgr.is_dark() else "#15803D"
                    item_status.setForeground(QColor(active_fg))
                else:
                    item_status.setForeground(QColor("#94A3B8"))
                self.member_table.setItem(r, 6, item_status)

                # Notes
                self.member_table.setItem(r, 7, QTableWidgetItem(active_rec.notes))

                # Set editable flags: Col 0 & 1 read only, Col 2..7 editable directly
                for col in range(8):
                    it = self.member_table.item(r, col)
                    if it:
                        if col in (0, 1):
                            it.setFlags(Qt.ItemFlag.ItemIsEnabled | Qt.ItemFlag.ItemIsSelectable)
                        else:
                            it.setFlags(Qt.ItemFlag.ItemIsEnabled | Qt.ItemFlag.ItemIsSelectable | Qt.ItemFlag.ItemIsEditable)

                if is_dirty:
                    self._highlight_dirty_row(r)
        finally:
            self._is_rendering_table = False

        auto_fit_table_columns(self.member_table)

    def _on_table_item_changed(self, item: QTableWidgetItem) -> None:
        """Handle direct cell editing on the member table and record dirty changes."""
        if getattr(self, "_is_rendering_table", False):
            return
        row = item.row()
        id_item = self.member_table.item(row, 1)
        if not id_item:
            return
        acc_id = id_item.text().strip()
        if not acc_id:
            return

        rec = self._dirty_records.get(acc_id)
        if not rec:
            orig = next((m for m in getattr(self, "_all_records", []) if m.account_id == acc_id), None)
            if orig:
                rec = MemberRecord(
                    id=orig.id,
                    account_id=orig.account_id,
                    full_name=orig.full_name,
                    department=orig.department,
                    default_sub_unit=orig.default_sub_unit,
                    machine_names=orig.machine_names,
                    is_active=orig.is_active,
                    notes=orig.notes,
                )
            else:
                return

        col = item.column()
        val = item.text().strip()
        if col == 2:
            rec.full_name = val or rec.account_id
        elif col == 3:
            rec.department = val
        elif col == 4:
            rec.default_sub_unit = val
        elif col == 5:
            rec.machine_names = normalize_machine_tokens(val)
        elif col == 6:
            rec.is_active = (
                val == t("member_roster.status_active")
                or t("member_roster.status_active").lower() in val.lower()
                or "active" in val.lower()
                or val == "1"
            )
        elif col == 7:
            rec.notes = val

        self._dirty_records[acc_id] = rec
        self._highlight_dirty_row(row)
        self._update_save_all_btn()

    def _on_table_selection_changed(self) -> None:
        """Switch between Single Member Form and Batch Edit Panel based on selection."""
        selected_rows = self.member_table.selectionModel().selectedRows()
        if not selected_rows:
            return

        if len(selected_rows) >= 2:
            # Batch Edit Mode
            self.single_form_widget.setVisible(False)
            self.batch_form_widget.setVisible(True)
            self.right_group.setTitle(t("member_roster.batch_edit_title", count=len(selected_rows)))
            self.lbl_batch_info.setText(
                t("member_roster.batch_selected_info", count=len(selected_rows))
            )
            self.btn_batch_apply.setText(t("member_roster.btn_batch_apply_count", count=len(selected_rows)))
            self._selected_member = None
            return

        # Single member mode
        self.batch_form_widget.setVisible(False)
        self.single_form_widget.setVisible(True)
        self.right_group.setTitle(t("member_roster.form_group_title"))

        row = selected_rows[0].row()
        id_item = self.member_table.item(row, 1)
        if not id_item:
            return
        acc_id = id_item.text().strip()
        rec = self._dirty_records.get(acc_id) or next(
            (m for m in getattr(self, "_all_records", []) if m.account_id == acc_id),
            None,
        )
        if rec:
            self._selected_member = rec
            self._is_populating_form = True
            try:
                self.txt_account_id.setText(rec.account_id)
                self.txt_account_id.setReadOnly(False)  # Allow editing account ID
                self.txt_full_name.setText(rec.full_name)
                self.combo_dept.setCurrentText(rec.department)
                self.combo_sub_unit.setEditText(rec.default_sub_unit)
                self.txt_machine_names.setText(getattr(rec, "machine_names", "") or "")
                self.chk_is_active.setChecked(rec.is_active)
                self.txt_notes.setText(rec.notes)
            finally:
                self._is_populating_form = False

    def _on_batch_apply_clicked(self) -> None:
        """Apply batch form values to all selected member rows."""
        selected_rows = self.member_table.selectionModel().selectedRows()
        if not selected_rows:
            return

        batch_dept = self.combo_batch_dept.currentText().strip()
        has_dept = batch_dept and batch_dept != t("member_roster.batch_no_change")

        batch_sub = self.combo_batch_subunit.currentText().strip()
        has_sub = batch_sub and batch_sub != t("member_roster.batch_no_change")

        batch_mach = self.txt_batch_machines.text().strip()
        append_mach = self.chk_batch_append_machine.isChecked()

        batch_status_txt = self.combo_batch_status.currentText().strip()
        has_status = batch_status_txt and batch_status_txt != t("member_roster.batch_no_change")
        is_active_val = (
            batch_status_txt == t("member_roster.status_active")
            or t("member_roster.status_active").lower() in batch_status_txt.lower()
            or "active" in batch_status_txt.lower()
        )

        batch_notes = self.txt_batch_notes.text().strip()

        for sel in selected_rows:
            r = sel.row()
            id_item = self.member_table.item(r, 1)
            if not id_item:
                continue
            acc_id = id_item.text().strip()

            rec = self._dirty_records.get(acc_id)
            if not rec:
                orig = next((m for m in getattr(self, "_all_records", []) if m.account_id == acc_id), None)
                if orig:
                    rec = MemberRecord(
                        id=orig.id,
                        account_id=orig.account_id,
                        full_name=orig.full_name,
                        department=orig.department,
                        default_sub_unit=orig.default_sub_unit,
                        machine_names=orig.machine_names,
                        is_active=orig.is_active,
                        notes=orig.notes,
                    )
                else:
                    continue

            if has_dept:
                rec.department = batch_dept
                item_d = self.member_table.item(r, 3)
                if item_d:
                    item_d.setText(batch_dept)

            if has_sub:
                rec.default_sub_unit = batch_sub
                item_s = self.member_table.item(r, 4)
                if item_s:
                    item_s.setText(batch_sub)

            if batch_mach:
                if append_mach and rec.machine_names:
                    rec.machine_names = normalize_machine_tokens(f"{rec.machine_names}, {batch_mach}")
                else:
                    rec.machine_names = normalize_machine_tokens(batch_mach)
                item_m = self.member_table.item(r, 5)
                if item_m:
                    item_m.setText(rec.machine_names)

            if has_status:
                rec.is_active = is_active_val
                item_st = self.member_table.item(r, 6)
                if item_st:
                    item_st.setText(
                        t("member_roster.status_active") if is_active_val else t("member_roster.status_inactive")
                    )

            if batch_notes:
                rec.notes = batch_notes
                item_n = self.member_table.item(r, 7)
                if item_n:
                    item_n.setText(batch_notes)

            self._dirty_records[acc_id] = rec
            self._highlight_dirty_row(r)

        self._update_save_all_btn()
        QMessageBox.information(
            self,
            t("common.notice"),
            t("member_roster.msg_batch_applied_staged", count=len(selected_rows)),
        )

    def _on_save_all_clicked(self) -> None:
        """Save all pending dirty edits into SQLite database via batch transaction."""
        if not self._dirty_records:
            QMessageBox.information(self, t("common.notice"), t("member_roster.msg_no_changes_to_save"))
            return

        records_to_save = list(self._dirty_records.values())
        count, errors = self.db_manager.update_members_batch(records_to_save)
        if count > 0:
            msg = t("member_roster.msg_batch_saved", count=count)
            if errors:
                msg += "\n" + t("member_roster.msg_batch_saved_errors", count=len(errors), details=", ".join(errors))
            QMessageBox.information(self, t("common.success"), msg)
            self._dirty_records.clear()
            self._update_save_all_btn()
            self._load_roster_data()
            self.roster_changed.emit()
        else:
            QMessageBox.critical(self, t("common.error"), t("member_roster.msg_db_save_error", error=", ".join(errors)))

    def closeEvent(self, event: Any) -> None:
        """Prompt to save pending batch edits before closing dialog."""
        if self._dirty_records:
            ans = QMessageBox.question(
                self,
                t("member_roster.unsaved_changes_title"),
                t("member_roster.unsaved_changes_body", count=len(self._dirty_records)),
                QMessageBox.StandardButton.Save | QMessageBox.StandardButton.Discard | QMessageBox.StandardButton.Cancel,
                QMessageBox.StandardButton.Save,
            )
            if ans == QMessageBox.StandardButton.Save:
                self._on_save_all_clicked()
                event.accept()
            elif ans == QMessageBox.StandardButton.Discard:
                self._dirty_records.clear()
                event.accept()
            else:
                event.ignore()
                return
        self._cleanup_subscriptions()
        super().closeEvent(event)

    def _cleanup_subscriptions(self) -> None:
        try:
            self.theme_mgr.theme_changed.disconnect(self._on_theme_changed)
        except Exception:
            pass
        try:
            get_i18n().unsubscribe(self.retranslate_ui)
        except Exception:
            pass

    def done(self, result: int) -> None:
        self._cleanup_subscriptions()
        super().done(result)

    def _clear_form(self) -> None:
        """Reset form inputs for adding a new member, reverting any staged edits of current member."""
        if self._selected_member:
            acc_id = self._selected_member.account_id
            if acc_id in self._dirty_records:
                del self._dirty_records[acc_id]
                row = self._find_row_by_account_id(acc_id)
                if row >= 0:
                    orig = next((m for m in getattr(self, "_all_records", []) if m.account_id == acc_id), None)
                    if orig:
                        self._sync_staged_record_to_table_row(row, orig)
                        self._unhighlight_dirty_row(row)
                self._update_save_all_btn()

        self._is_populating_form = True
        try:
            self.member_table.clearSelection()
            self._selected_member = None
            self.txt_account_id.setReadOnly(False)
            self.txt_account_id.clear()
            self.txt_full_name.clear()
            self.combo_dept.setCurrentIndex(0)
            self.combo_sub_unit.setCurrentIndex(0)
            self.combo_sub_unit.setEditText("")
            self.txt_machine_names.clear()
            self.chk_is_active.setChecked(True)
            self.txt_notes.clear()
            self.txt_account_id.setFocus()
        finally:
            self._is_populating_form = False

    def _on_add_member(self) -> None:
        """Handle '+ Thêm thành viên mới' action."""
        acc_id = self.txt_account_id.text().strip()
        dept = self.combo_dept.currentText().strip()
        if not acc_id:
            QMessageBox.warning(self, t("msg.error.missing_info_title"), t("member_roster.msg_missing_account"))
            self.txt_account_id.setFocus()
            return
        if not dept:
            QMessageBox.warning(self, t("msg.error.missing_info_title"), t("member_roster.msg_missing_dept"))
            self.combo_dept.setFocus()
            return

        rec = MemberRecord(
            account_id=acc_id,
            full_name=self.txt_full_name.text().strip() or acc_id,
            department=dept,
            default_sub_unit=self.combo_sub_unit.currentText().strip(),
            machine_names=normalize_machine_tokens(self.txt_machine_names.text()),
            is_active=self.chk_is_active.isChecked(),
            notes=self.txt_notes.text().strip(),
        )

        ok, msg = self.db_manager.add_member(rec)
        if ok:
            QMessageBox.information(self, t("common.success"), msg)
            self._load_roster_data()
            self._clear_form()
            self.roster_changed.emit()
        else:
            QMessageBox.critical(self, t("common.error"), msg)

    def _on_update_member(self) -> None:
        """Handle 'Cập nhật thông tin' action, supporting account_id modification and saving all staged edits."""
        if not self._selected_member:
            selected_rows = self.member_table.selectionModel().selectedRows()
            if selected_rows:
                row = selected_rows[0].row()
                acc_id = self.member_table.item(row, 1).text().strip()
                self._selected_member = next(
                    (m for m in getattr(self, "_all_records", []) if m.account_id == acc_id),
                    None,
                )

        if not self._selected_member:
            QMessageBox.warning(self, t("msg.error.not_selected_title"), t("member_roster.msg_select_to_update"))
            return

        acc_id = self.txt_account_id.text().strip()
        dept = self.combo_dept.currentText().strip()
        if not acc_id:
            QMessageBox.warning(self, t("msg.error.missing_info_title"), t("member_roster.msg_account_empty"))
            self.txt_account_id.setFocus()
            return
        if not dept:
            QMessageBox.warning(self, t("msg.error.missing_info_title"), t("member_roster.msg_dept_empty"))
            self.combo_dept.setFocus()
            return

        rec = MemberRecord(
            id=self._selected_member.id,
            account_id=acc_id,
            full_name=self.txt_full_name.text().strip() or acc_id,
            department=dept,
            default_sub_unit=self.combo_sub_unit.currentText().strip(),
            machine_names=normalize_machine_tokens(self.txt_machine_names.text()),
            is_active=self.chk_is_active.isChecked(),
            notes=self.txt_notes.text().strip(),
        )

        self._dirty_records[acc_id] = rec
        row = self._find_row_by_account_id(acc_id)
        if row >= 0:
            self._sync_staged_record_to_table_row(row, rec)
            self._highlight_dirty_row(row)
        self._update_save_all_btn()

        # Save all staged changes into DB
        self._on_save_all_clicked()

    def _on_delete_member(self) -> None:
        """Handle 'Xóa thành viên' action."""
        acc_id = self.txt_account_id.text().strip()
        member_id = self._selected_member.id if self._selected_member else None
        if not acc_id and member_id is None:
            QMessageBox.warning(self, t("msg.error.not_selected_title"), t("member_roster.msg_select_to_delete"))
            return

        confirm = QMessageBox.question(
            self,
            t("msg.confirm.delete_member_title"),
            t("msg.confirm.delete_member_body", account_id=acc_id),
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            QMessageBox.StandardButton.No,
        )
        if confirm != QMessageBox.StandardButton.Yes:
            return

        ok, msg = self.db_manager.delete_member(acc_id, member_id=member_id)
        if ok:
            QMessageBox.information(self, t("common.success"), msg)
            self._clear_form()
            self._load_roster_data()
            self.roster_changed.emit()
        else:
            QMessageBox.critical(self, t("common.error"), msg)
