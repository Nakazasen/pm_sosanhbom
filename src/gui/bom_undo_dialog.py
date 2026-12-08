"""Preview and confirmation dialog for Step 4 BOM source file Undo."""

from __future__ import annotations

from pathlib import Path

from PyQt6.QtCore import Qt
from PyQt6.QtGui import QColor, QFont
from PyQt6.QtWidgets import (
    QButtonGroup,
    QDialog,
    QFileDialog,
    QFrame,
    QGroupBox,
    QHBoxLayout,
    QLabel,
    QMessageBox,
    QPushButton,
    QRadioButton,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)

from src.gui.styles import (
    apply_smart_dialog_geometry,
    auto_fit_table_columns,
    get_theme_manager,
    setup_interactive_table,
)
from src.services.bom_source_undo import (
    MachineUndoPlan,
    UndoBatchResult,
    discover_undo_machine_dirs,
    execute_undo_plans,
    inspect_machine_undo_plan,
)
from src.core.path_utils import get_app_base_dir, safe_dialog_start_dir
from src.ui.i18n import get_i18n, t


class BomSourceUndoDialog(QDialog):
    """Modal preview dialog for restoring archived member & PLM/R3 files back to BOM folders."""

    def __init__(
        self,
        initial_targets: list[tuple[Path, str, str]],
        source_label: str = "",
        default_browse_dir: Path | None = None,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self._targets: list[tuple[Path, str, str]] = list(initial_targets)
        self._is_kanban_source = bool(
            not source_label
            or source_label == t("leader.step4.undo_source_kanban", count=len(initial_targets))
        )
        self._source_label = source_label
        self._default_browse_dir = default_browse_dir or (
            initial_targets[0][0].parent if initial_targets else Path.cwd()
        )
        self._plans: list[MachineUndoPlan] = []
        self.undo_result: UndoBatchResult | None = None

        self.setWindowTitle(t("leader.step4.undo_dlg_title"))
        self._init_ui()
        self._scan_and_populate()
        get_i18n().subscribe(self.retranslate_ui)
        apply_smart_dialog_geometry(
            self,
            ideal_w=960,
            ideal_h=620,
            min_w=680,
            min_h=420,
        )

    def _init_ui(self) -> None:
        lay = QVBoxLayout(self)
        lay.setContentsMargins(12, 12, 12, 12)
        lay.setSpacing(8)

        # Header / scope bar
        h_top = QHBoxLayout()
        h_top.setSpacing(8)
        self.lbl_scope = QLabel()
        self.lbl_scope.setWordWrap(True)
        self.lbl_scope.setFont(QFont("Calibri", 10, QFont.Weight.Bold))
        h_top.addWidget(self.lbl_scope, stretch=1)

        self.btn_browse_folder = QPushButton(t("leader.step4.undo_btn_browse_other"))
        self.btn_browse_folder.setIcon(get_theme_manager().get_styled_icon("folder"))
        self.btn_browse_folder.setStyleSheet("padding: 5px 10px;")
        self.btn_browse_folder.clicked.connect(self._on_browse_folder_clicked)
        h_top.addWidget(self.btn_browse_folder)

        self.btn_rescan = QPushButton(t("leader.step4.undo_btn_rescan"))
        self.btn_rescan.setIcon(get_theme_manager().get_styled_icon("refresh"))
        self.btn_rescan.setStyleSheet("padding: 5px 10px;")
        self.btn_rescan.clicked.connect(self._scan_and_populate)
        h_top.addWidget(self.btn_rescan)
        lay.addLayout(h_top)

        # Option A group for handling BOM_<Code>.xlsm
        self.grp_bom_option = QGroupBox(t("leader.step4.undo_grp_bom_option"))
        opt_lay = QVBoxLayout(self.grp_bom_option)
        opt_lay.setContentsMargins(10, 8, 10, 8)
        opt_lay.setSpacing(4)

        self.radio_archive_bom = QRadioButton(t("leader.step4.undo_opt_archive_bom"))
        self.radio_keep_bom = QRadioButton(t("leader.step4.undo_opt_keep_bom"))
        self.radio_archive_bom.setChecked(True)

        self._bom_opt_group = QButtonGroup(self)
        self._bom_opt_group.addButton(self.radio_archive_bom)
        self._bom_opt_group.addButton(self.radio_keep_bom)
        self.radio_archive_bom.toggled.connect(self._on_bom_option_changed)

        opt_lay.addWidget(self.radio_archive_bom)
        opt_lay.addWidget(self.radio_keep_bom)
        lay.addWidget(self.grp_bom_option)

        # Fail-closed conflict banner
        self.conflict_frame = QFrame()
        c_lay = QHBoxLayout(self.conflict_frame)
        c_lay.setContentsMargins(10, 8, 10, 8)
        self.lbl_conflict_banner = QLabel()
        self.lbl_conflict_banner.setWordWrap(True)
        self.lbl_conflict_banner.setFont(QFont("Calibri", 10, QFont.Weight.Bold))
        c_lay.addWidget(self.lbl_conflict_banner)
        self.conflict_frame.setVisible(False)
        lay.addWidget(self.conflict_frame)

        # Preview table
        self.table = QTableWidget(0, 7)
        self.table.setHorizontalHeaderLabels(
            [
                "",
                t("leader.step4.undo_col_code"),
                t("leader.step4.undo_col_model"),
                t("leader.step4.undo_col_pt"),
                t("leader.step4.undo_col_plm_r3"),
                t("leader.step4.undo_col_bom"),
                t("leader.step4.undo_col_status"),
            ]
        )
        setup_interactive_table(
            self.table,
            default_widths={0: 36, 1: 120, 2: 90, 3: 75, 4: 90, 5: 190},
            stretch_cols=[6],
            auto_fit=False,
        )
        self.table.itemChanged.connect(self._on_table_item_changed)
        lay.addWidget(self.table, stretch=1)

        # Footer controls
        h_foot = QHBoxLayout()
        h_foot.setSpacing(8)
        self.btn_select_valid = QPushButton(t("leader.step4.undo_btn_select_valid"))
        self.btn_select_valid.setStyleSheet("padding: 5px 10px;")
        self.btn_select_valid.clicked.connect(self._on_select_valid_clicked)
        h_foot.addWidget(self.btn_select_valid)

        self.btn_deselect_all = QPushButton(t("leader.step4.btn_deselect_all"))
        self.btn_deselect_all.setStyleSheet("padding: 5px 10px;")
        self.btn_deselect_all.clicked.connect(self._on_deselect_all_clicked)
        h_foot.addWidget(self.btn_deselect_all)

        self.lbl_summary = QLabel()
        self.lbl_summary.setStyleSheet("font-weight: bold;")
        h_foot.addWidget(self.lbl_summary)
        h_foot.addStretch()

        self.btn_cancel = QPushButton(t("common.cancel"))
        self.btn_cancel.setStyleSheet("padding: 6px 14px;")
        self.btn_cancel.clicked.connect(self.reject)
        h_foot.addWidget(self.btn_cancel)

        self.btn_execute = QPushButton(t("leader.step4.undo_btn_execute"))
        self.btn_execute.setIcon(get_theme_manager().get_styled_icon("rotate-ccw", color="#FFFFFF"))
        self.btn_execute.setFont(QFont("Calibri", 10, QFont.Weight.Bold))
        self.btn_execute.setStyleSheet(
            "QPushButton { background-color: #D97706; color: #FFFFFF; padding: 6px 16px; border-radius: 4px; }"
            "QPushButton:disabled { background-color: #94A3B8; color: #E2E8F0; }"
        )
        self.btn_execute.clicked.connect(self._on_execute_clicked)
        h_foot.addWidget(self.btn_execute)
        lay.addLayout(h_foot)

        self._apply_banner_theme()

    def _unsubscribe_i18n(self) -> None:
        try:
            get_i18n().unsubscribe(self.retranslate_ui)
        except Exception:
            pass

    def done(self, r: int) -> None:
        self._unsubscribe_i18n()
        super().done(r)

    def closeEvent(self, event) -> None:
        self._unsubscribe_i18n()
        super().closeEvent(event)

    def retranslate_ui(self, _lang: str | None = None) -> None:
        """Update all visible labels dynamically when UI language changes (VI / JA / ZH)."""
        self.setWindowTitle(t("leader.step4.undo_dlg_title"))
        self.btn_browse_folder.setText(t("leader.step4.undo_btn_browse_other"))
        self.btn_rescan.setText(t("leader.step4.undo_btn_rescan"))
        self.grp_bom_option.setTitle(t("leader.step4.undo_grp_bom_option"))
        self.radio_archive_bom.setText(t("leader.step4.undo_opt_archive_bom"))
        self.radio_keep_bom.setText(t("leader.step4.undo_opt_keep_bom"))
        self.table.setHorizontalHeaderLabels(
            [
                "",
                t("leader.step4.undo_col_code"),
                t("leader.step4.undo_col_model"),
                t("leader.step4.undo_col_pt"),
                t("leader.step4.undo_col_plm_r3"),
                t("leader.step4.undo_col_bom"),
                t("leader.step4.undo_col_status"),
            ]
        )
        self.btn_select_valid.setText(t("leader.step4.undo_btn_select_valid"))
        self.btn_deselect_all.setText(t("leader.step4.btn_deselect_all"))
        self.btn_cancel.setText(t("common.cancel"))
        self.btn_execute.setText(t("leader.step4.undo_btn_execute"))
        if self._is_kanban_source:
            self._source_label = t("leader.step4.undo_source_kanban", count=len(self._targets))
        self._update_scope_label()
        self._on_bom_option_changed()

    def should_archive_master_bom(self) -> bool:
        return self.radio_archive_bom.isChecked()

    def _apply_banner_theme(self) -> None:
        is_dark = get_theme_manager().is_dark()
        if is_dark:
            self.conflict_frame.setStyleSheet(
                "QFrame { background-color: #450A0A; border: 1px solid #EF4444; border-radius: 6px; }"
                "QLabel { color: #FCA5A5; background: transparent; border: none; }"
            )
        else:
            self.conflict_frame.setStyleSheet(
                "QFrame { background-color: #FEF2F2; border: 1px solid #EF4444; border-radius: 6px; }"
                "QLabel { color: #991B1B; background: transparent; border: none; }"
            )

    def _update_scope_label(self) -> None:
        src = self._source_label or (str(self._default_browse_dir) if self._default_browse_dir else "-")
        self.lbl_scope.setText(t("leader.step4.undo_lbl_scope", source=src))

    def _on_browse_folder_clicked(self) -> None:
        start = safe_dialog_start_dir(self._default_browse_dir, fallback=get_app_base_dir())
        chosen = QFileDialog.getExistingDirectory(
            self,
            t("leader.step4.undo_dlg_pick_folder_title"),
            start,
        )
        if not chosen:
            return
        chosen_path = Path(chosen)
        found_dirs = discover_undo_machine_dirs(chosen_path)
        if not found_dirs:
            QMessageBox.warning(
                self,
                t("common.notice"),
                t("leader.step4.undo_msg_no_bom_dirs_body", path=chosen),
            )
            return
        self._default_browse_dir = chosen_path
        self._is_kanban_source = False
        self._source_label = chosen
        self._targets = [(d, "", "") for d in found_dirs]
        self._scan_and_populate()

    def _scan_and_populate(self) -> None:
        self._plans = [
            inspect_machine_undo_plan(m_dir, machine_code=code, model_name=model)
            for m_dir, code, model in self._targets
        ]
        self._update_scope_label()
        self._populate_table()
        self._update_summary_and_gate()

    def _format_plan_status(self, plan: MachineUndoPlan, archive_bom: bool) -> str:
        if plan.lock_files and plan.collision_files:
            return t(
                "leader.step4.undo_status_locked",
                files=", ".join(plan.lock_files),
            ) + " | " + t(
                "leader.step4.undo_status_collision",
                files=", ".join(plan.collision_files),
            )
        if plan.lock_files:
            return t("leader.step4.undo_status_locked", files=", ".join(plan.lock_files))
        if plan.collision_files:
            return t("leader.step4.undo_status_collision", files=", ".join(plan.collision_files))
        if plan.is_actionable(archive_bom):
            return t("leader.step4.undo_status_ready")
        return t("leader.step4.undo_status_empty")

    def _populate_table(self) -> None:
        archive_bom = self.should_archive_master_bom()
        has_any_restorable_or_conflict = any(
            p.restorable_count > 0 or p.has_conflict for p in self._plans
        )
        is_dark = get_theme_manager().is_dark()
        conflict_bg = QColor("#7F1D1D") if is_dark else QColor("#FEE2E2")
        conflict_fg = QColor("#FECACA") if is_dark else QColor("#991B1B")
        muted_fg = QColor("#94A3B8") if is_dark else QColor("#64748B")
        ok_fg = QColor("#34D399") if is_dark else QColor("#047857")

        self.table.blockSignals(True)
        try:
            self.table.setRowCount(len(self._plans))
            for row_idx, plan in enumerate(self._plans):
                should_check = (
                    (plan.restorable_count > 0 or plan.has_conflict)
                    if has_any_restorable_or_conflict
                    else plan.has_master_bom
                )

                chk_item = QTableWidgetItem("")
                chk_item.setFlags(
                    Qt.ItemFlag.ItemIsEnabled
                    | Qt.ItemFlag.ItemIsSelectable
                    | Qt.ItemFlag.ItemIsUserCheckable
                )
                chk_item.setCheckState(
                    Qt.CheckState.Checked if should_check else Qt.CheckState.Unchecked
                )
                self.table.setItem(row_idx, 0, chk_item)

                code_item = QTableWidgetItem(plan.machine_code)
                code_item.setData(Qt.ItemDataRole.UserRole, row_idx)
                code_item.setToolTip(str(plan.machine_dir))
                model_item = QTableWidgetItem(plan.model_name or "-")
                pt_item = QTableWidgetItem(str(len(plan.member_files)))
                pt_item.setTextAlignment(Qt.AlignmentFlag.AlignCenter)

                pr_txt = f"{len(plan.plm_files)} / {len(plan.r3_files)}"
                pr_item = QTableWidgetItem(pr_txt)
                pr_item.setTextAlignment(Qt.AlignmentFlag.AlignCenter)

                bom_names = ", ".join(f.name for f in plan.master_bom_files) if plan.master_bom_files else "-"
                bom_item = QTableWidgetItem(bom_names)

                status_txt = self._format_plan_status(plan, archive_bom)
                status_item = QTableWidgetItem(status_txt)

                row_items = (code_item, model_item, pt_item, pr_item, bom_item, status_item)
                for col_offset, it in enumerate(row_items, start=1):
                    it.setFlags(Qt.ItemFlag.ItemIsEnabled | Qt.ItemFlag.ItemIsSelectable)
                    if plan.has_conflict:
                        it.setBackground(conflict_bg)
                        it.setForeground(conflict_fg)
                    elif plan.is_actionable(archive_bom) and col_offset == 6:
                        it.setForeground(ok_fg)
                    elif not plan.is_actionable(archive_bom) and col_offset == 6:
                        it.setForeground(muted_fg)
                    self.table.setItem(row_idx, col_offset, it)
        finally:
            self.table.blockSignals(False)

        auto_fit_table_columns(self.table)

    def _on_bom_option_changed(self, checked: bool = False) -> None:
        del checked
        archive_bom = self.should_archive_master_bom()
        is_dark = get_theme_manager().is_dark()
        muted_fg = QColor("#94A3B8") if is_dark else QColor("#64748B")
        ok_fg = QColor("#34D399") if is_dark else QColor("#047857")
        conflict_fg = QColor("#FECACA") if is_dark else QColor("#991B1B")

        self.table.blockSignals(True)
        try:
            for row_idx, plan in enumerate(self._plans):
                status_item = self.table.item(row_idx, 6)
                if status_item is None:
                    continue
                status_item.setText(self._format_plan_status(plan, archive_bom))
                if plan.has_conflict:
                    status_item.setForeground(conflict_fg)
                elif plan.is_actionable(archive_bom):
                    status_item.setForeground(ok_fg)
                else:
                    status_item.setForeground(muted_fg)
        finally:
            self.table.blockSignals(False)
        self._update_summary_and_gate()

    def _on_table_item_changed(self, item: QTableWidgetItem) -> None:
        if item.column() == 0:
            self._update_summary_and_gate()

    def _get_checked_plans(self) -> list[MachineUndoPlan]:
        checked: list[MachineUndoPlan] = []
        for row_idx, plan in enumerate(self._plans):
            chk_item = self.table.item(row_idx, 0)
            if chk_item is not None and chk_item.checkState() == Qt.CheckState.Checked:
                checked.append(plan)
        return checked

    def _update_summary_and_gate(self) -> None:
        archive_bom = self.should_archive_master_bom()
        checked_plans = self._get_checked_plans()
        checked_conflicts = [p for p in checked_plans if p.has_conflict]
        checked_actionable = [
            p for p in checked_plans if not p.has_conflict and p.is_actionable(archive_bom)
        ]

        conflict_count = len(checked_conflicts)
        self.lbl_summary.setText(
            t(
                "leader.step4.undo_lbl_summary",
                selected=len(checked_actionable),
                conflicts=conflict_count,
            )
        )

        if conflict_count > 0:
            self.lbl_conflict_banner.setText(
                t("leader.step4.undo_banner_blocked", count=conflict_count)
            )
            self.conflict_frame.setVisible(True)
            self.btn_execute.setEnabled(False)
        else:
            self.conflict_frame.setVisible(False)
            self.btn_execute.setEnabled(len(checked_actionable) > 0)

    def _on_select_valid_clicked(self) -> None:
        archive_bom = self.should_archive_master_bom()
        self.table.blockSignals(True)
        try:
            for row_idx, plan in enumerate(self._plans):
                chk_item = self.table.item(row_idx, 0)
                if chk_item is None:
                    continue
                valid = (not plan.has_conflict) and plan.is_actionable(archive_bom)
                chk_item.setCheckState(
                    Qt.CheckState.Checked if valid else Qt.CheckState.Unchecked
                )
        finally:
            self.table.blockSignals(False)
        self._update_summary_and_gate()

    def _on_deselect_all_clicked(self) -> None:
        self.table.blockSignals(True)
        try:
            for row_idx in range(self.table.rowCount()):
                chk_item = self.table.item(row_idx, 0)
                if chk_item is not None:
                    chk_item.setCheckState(Qt.CheckState.Unchecked)
        finally:
            self.table.blockSignals(False)
        self._update_summary_and_gate()

    def _on_execute_clicked(self) -> None:
        selected = self._get_checked_plans()
        if not selected:
            return
        fresh_plans = [
            inspect_machine_undo_plan(
                p.machine_dir,
                machine_code=p.machine_code,
                model_name=p.model_name,
            )
            for p in selected
        ]
        if any(p.has_conflict for p in fresh_plans):
            self._scan_and_populate()
            return
        res = execute_undo_plans(
            fresh_plans,
            archive_master_bom=self.should_archive_master_bom(),
        )
        if res.errors and not res.ok_codes:
            self._scan_and_populate()
            return
        self.undo_result = res
        self.accept()
