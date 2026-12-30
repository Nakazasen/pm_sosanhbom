"""Standalone reusable widgets & worker extracted from `leader_view.py`.

Contains:
- `BatchReconciliationWorker`
- `WizardStepHeader`
- `MachineBatchPickerDialog`
- `BomKanbanCardWidget`
- `KPICardWidget`
"""

from __future__ import annotations

import logging
from pathlib import Path
import re
from typing import Any, Callable

from PyQt6.QtCore import QObject, Qt, pyqtSignal, pyqtSlot
from PyQt6.QtGui import QColor, QFont, QIcon
from PyQt6.QtWidgets import (
    QAbstractItemView,
    QCheckBox,
    QDialog,
    QFrame,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QMessageBox,
    QPushButton,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)

from src.core.leader_models import MachineKanbanStatus
from src.core.reconciliation import ReconciliationEngine
from src.gui.styles import (
    apply_smart_dialog_geometry,
    get_theme_manager,
    setup_interactive_table,
)
from src.reporting.excel_generator import ExcelReportGenerator
from src.ui.i18n import get_i18n, sanitize_error_for_user, t

logger = logging.getLogger(__name__)


class BatchReconciliationWorker(QObject):
    """Executes multi-stage batch reconciliation in background thread."""

    progress = pyqtSignal(int, str)  # percent, message
    finished = pyqtSignal(object)    # ReconciliationResult
    error = pyqtSignal(str)          # error message

    def __init__(
        self,
        collected_cttt: list[dict[str, Any]],
        plm_path: Path | None,
        r3_path: Path | None,
        model_name: str,
    ) -> None:
        super().__init__()
        self.collected_cttt = collected_cttt
        self.plm_path = plm_path
        self.r3_path = r3_path
        self.model_name = model_name

    @pyqtSlot()
    def run(self) -> None:
        """Run batch reconciliation pipeline."""
        try:
            import pandas as pd

            self.progress.emit(10, t("leader.worker.progress_cttt"))
            df_cttt = pd.DataFrame(self.collected_cttt)

            self.progress.emit(30, t("leader.worker.progress_plm"))
            df_plm = pd.DataFrame()
            if self.plm_path and self.plm_path.exists():
                try:
                    df_plm = ExcelReportGenerator._extract_plm_df(self.plm_path)
                except Exception as ex:
                    logger.warning("Error reading PLM file: %s", ex)

            self.progress.emit(55, t("leader.worker.progress_r3"))
            df_r3 = pd.DataFrame()
            if self.r3_path and self.r3_path.exists():
                try:
                    from src.automation.sap.parser import parse_r3_cs12_file

                    df_r3 = parse_r3_cs12_file(self.r3_path)
                except Exception:
                    try:
                        df_r3 = pd.read_excel(self.r3_path)
                    except Exception as ex:
                        logger.warning("Error reading R3 file: %s", ex)

            self.progress.emit(75, t("leader.worker.progress_reconcile"))
            engine = ReconciliationEngine()
            result = engine.run_full_reconciliation(
                cttt_data=df_cttt,
                plm_data=df_plm,
                r3_data=df_r3,
            )

            self.progress.emit(100, t("leader.worker.progress_done", status=result.overall_status))
            self.finished.emit(result)
        except Exception as exc:
            logger.error("Batch reconciliation error: %s", exc)
            self.error.emit(sanitize_error_for_user(exc))


class WizardStepHeader(QWidget):
    """Visual 4-step progress header with breadcrumbs and state indicators."""

    step_clicked = pyqtSignal(int)

    STEP_NAMES = [
        "1. Lập Dự Án && Phân Công",
        "2. Tải && Xử Lý Nguồn BOM",
        "3. Theo dõi tổng hợp file của phụ trách",
        "4. So Sánh BOM Tổng && Báo Cáo",
    ]
    STEP_NAME_KEYS = [
        "leader.wizard.step1",
        "leader.wizard.step2",
        "leader.wizard.step3",
        "leader.wizard.step4",
    ]

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.current_step = 0
        self.step_completed_flags = [False, False, False, False]
        self._buttons: list[QPushButton] = []
        self._init_ui()
        get_i18n().subscribe(self.retranslate_ui)

    def _init_ui(self) -> None:
        layout = QHBoxLayout(self)
        layout.setContentsMargins(4, 4, 4, 4)
        layout.setSpacing(6)

        for idx, key in enumerate(self.STEP_NAME_KEYS):
            btn = QPushButton(t(key))
            btn.setFont(QFont("Calibri", 10, QFont.Weight.Bold))
            btn.setMinimumHeight(34)
            btn.setCursor(Qt.CursorShape.PointingHandCursor)
            btn.clicked.connect(lambda checked=False, i=idx: self._handle_step_click(i))
            layout.addWidget(btn, stretch=1)
            self._buttons.append(btn)

        self._refresh_styles()

    def closeEvent(self, event: Any) -> None:
        try:
            get_i18n().unsubscribe(self.retranslate_ui)
        except Exception:
            pass
        super().closeEvent(event)

    def retranslate_ui(self) -> None:
        self._refresh_styles()

    def set_active_step(self, step_idx: int) -> None:
        """Set the active wizard step (0-indexed)."""
        if 0 <= step_idx < len(self.STEP_NAMES):
            self.current_step = step_idx
            self._refresh_styles()

    def set_step_completed(self, step_idx: int, completed: bool = True) -> None:
        """Mark a step as completed."""
        if 0 <= step_idx < len(self.STEP_NAMES):
            self.step_completed_flags[step_idx] = completed
            self._refresh_styles()

    def _handle_step_click(self, step_idx: int) -> None:
        if (
            step_idx <= self.current_step
            or self.step_completed_flags[step_idx]
            or (step_idx > 0 and self.step_completed_flags[step_idx - 1])
            or (step_idx == 2 and self.step_completed_flags[0])
        ):
            self.step_clicked.emit(step_idx)

    def _refresh_styles(self) -> None:
        theme_mgr = get_theme_manager()
        is_dark = theme_mgr.is_dark()
        for idx, btn in enumerate(self._buttons):
            title = t(self.STEP_NAME_KEYS[idx])
            btn.setText(title)
            if idx == self.current_step:
                btn.setIcon(QIcon())
                btn.setStyleSheet(
                    "background-color: #0078D4; color: white; border: 2px solid #005A9E; "
                    "border-radius: 4px; padding: 4px 8px; font-weight: bold;"
                )
            elif self.step_completed_flags[idx]:
                done_fg = "#34D399" if is_dark else "#2E7D32"
                done_bg = "#064E3B" if is_dark else "#E8F5E9"
                done_bd = "#059669" if is_dark else "#A5D6A7"
                btn.setIcon(theme_mgr.get_styled_icon("check-circle", color=done_fg))
                btn.setStyleSheet(
                    f"background-color: {done_bg}; color: {done_fg}; border: 1px solid {done_bd}; "
                    "border-radius: 4px; padding: 4px 8px; font-weight: bold;"
                )
            else:
                idle_bg = "#1E293B" if is_dark else "#F5F5F5"
                idle_fg = "#94A3B8" if is_dark else "#757575"
                idle_bd = "#334155" if is_dark else "#E0E0E0"
                btn.setIcon(QIcon())
                btn.setStyleSheet(
                    f"background-color: {idle_bg}; color: {idle_fg}; border: 1px solid {idle_bd}; "
                    "border-radius: 4px; padding: 4px 8px;"
                )


class MachineBatchPickerDialog(QDialog):
    """Fast searchable multi-machine picker supporting clipboard paste & status quick-filters."""

    def __init__(
        self,
        rows: list[dict[str, Any]],
        *,
        preselected_codes: set[str] | None = None,
        title: str | None = None,
        confirm_label: str | None = None,
        show_cttt_ok_filter: bool = False,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self._rows = list(rows)
        self._preselected = {c.strip().upper() for c in (preselected_codes or set()) if c}
        self._show_cttt_ok_filter = bool(show_cttt_ok_filter)
        self._selected_result: list[str] = []

        self.setWindowTitle(title or t("leader.picker_dlg.title"))
        self._init_ui(confirm_label=confirm_label)
        self._apply_theme()
        get_theme_manager().theme_changed.connect(self._apply_theme)
        apply_smart_dialog_geometry(
            self,
            ideal_w=860,
            ideal_h=540,
            min_w=640,
            min_h=400,
            max_w_ratio=0.92,
            max_h_ratio=0.86,
            margin_bottom=20,
        )
        self._populate_rows()

    def _apply_theme(self, effective_theme: str | None = None) -> None:
        is_dark = (
            effective_theme == "dark"
            if effective_theme is not None
            else get_theme_manager().is_dark()
        )
        hint_color = "#CBD5E1" if is_dark else "#475569"
        if hasattr(self, "lbl_hint"):
            self.lbl_hint.setStyleSheet(f"font-size: 11px; color: {hint_color};")

    def _disconnect_theme(self) -> None:
        try:
            get_theme_manager().theme_changed.disconnect(self._apply_theme)
        except (TypeError, RuntimeError):
            pass

    def done(self, result: int) -> None:
        self._disconnect_theme()
        super().done(result)

    def closeEvent(self, event: Any) -> None:
        self._disconnect_theme()
        super().closeEvent(event)

    def _init_ui(self, *, confirm_label: str | None = None) -> None:
        lay = QVBoxLayout(self)
        lay.setContentsMargins(10, 10, 10, 10)
        lay.setSpacing(8)

        self.lbl_hint = QLabel(t("leader.picker_dlg.desc"))
        self.lbl_hint.setWordWrap(True)
        lay.addWidget(self.lbl_hint)

        r1 = QHBoxLayout()
        r1.setSpacing(6)
        self.edit_search = QLineEdit()
        self.edit_search.setClearButtonEnabled(True)
        self.edit_search.setPlaceholderText(t("leader.picker_dlg.ph_search"))
        self.edit_search.textChanged.connect(self._apply_search_filter)
        r1.addWidget(self.edit_search, stretch=1)

        self.btn_pick_all = QPushButton(t("leader.step4.btn_select_all"))
        self.btn_pick_all.clicked.connect(lambda: self._bulk_set_checked(lambda _row: True))
        r1.addWidget(self.btn_pick_all)

        self.btn_pick_none = QPushButton(t("leader.step4.btn_deselect_all"))
        self.btn_pick_none.clicked.connect(lambda: self._bulk_set_checked(lambda _row: False, visible_only=False))
        r1.addWidget(self.btn_pick_none)

        self.btn_pick_missing_bom = QPushButton(t("leader.step4.btn_select_missing"))
        self.btn_pick_missing_bom.clicked.connect(
            lambda: self._bulk_set_checked(lambda row: not bool(row.get("has_bom")))
        )
        r1.addWidget(self.btn_pick_missing_bom)

        self.btn_pick_ready_src = QPushButton(t("leader.picker_dlg.btn_ready_sources"))
        self.btn_pick_ready_src.clicked.connect(
            lambda: self._bulk_set_checked(lambda row: bool(row.get("has_plm")) and bool(row.get("has_r3")))
        )
        r1.addWidget(self.btn_pick_ready_src)

        if self._show_cttt_ok_filter:
            self.btn_pick_cttt_ok = QPushButton(t("leader.picker_dlg.btn_cttt_ok"))
            self.btn_pick_cttt_ok.clicked.connect(
                lambda: self._bulk_set_checked(lambda row: bool(row.get("cttt_ready")))
            )
            r1.addWidget(self.btn_pick_cttt_ok)
        lay.addLayout(r1)

        r2 = QHBoxLayout()
        r2.setSpacing(6)
        self.edit_paste_codes = QLineEdit()
        self.edit_paste_codes.setClearButtonEnabled(True)
        self.edit_paste_codes.setPlaceholderText(t("leader.picker_dlg.ph_paste_codes"))
        r2.addWidget(self.edit_paste_codes, stretch=1)

        self.btn_apply_paste = QPushButton(t("leader.picker_dlg.btn_apply_paste"))
        self.btn_apply_paste.setStyleSheet(
            "background-color: #0284C7; color: white; font-weight: bold; padding: 4px 10px; border-radius: 4px;"
        )
        self.btn_apply_paste.clicked.connect(self._apply_pasted_codes)
        r2.addWidget(self.btn_apply_paste)
        lay.addLayout(r2)

        self.lbl_paste_feedback = QLabel("")
        self.lbl_paste_feedback.setStyleSheet("font-size: 11px; color: #0F766E;")
        self.lbl_paste_feedback.setVisible(False)
        lay.addWidget(self.lbl_paste_feedback)

        self.table = QTableWidget(0, 7)
        self.table.setHorizontalHeaderLabels([
            t("leader.picker_dlg.col_select"),
            t("leader.picker_dlg.col_code"),
            t("leader.picker_dlg.col_model"),
            t("leader.picker_dlg.col_plm"),
            t("leader.picker_dlg.col_r3"),
            t("leader.picker_dlg.col_cttt"),
            t("leader.picker_dlg.col_bom"),
        ])
        self.table.verticalHeader().setDefaultSectionSize(30)
        self.table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.table.setAlternatingRowColors(True)
        setup_interactive_table(
            self.table,
            default_widths={0: 62, 1: 125, 2: 105, 3: 75, 4: 75, 5: 120, 6: 165},
            min_widths={0: 54, 1: 100, 2: 80, 3: 60, 4: 60, 5: 90, 6: 120},
            stretch_cols=[6],
        )
        lay.addWidget(self.table, stretch=1)

        bottom = QHBoxLayout()
        self.lbl_count = QLabel(t("leader.step4.lbl_selected_count", selected=0, total=len(self._rows)))
        self.lbl_count.setStyleSheet("font-weight: bold;")
        bottom.addWidget(self.lbl_count)
        bottom.addStretch()

        self.btn_cancel = QPushButton(t("common.cancel"))
        self.btn_cancel.clicked.connect(self.reject)
        bottom.addWidget(self.btn_cancel)

        self.btn_confirm = QPushButton(confirm_label or t("leader.picker_dlg.btn_confirm"))
        self.btn_confirm.setStyleSheet(
            "background-color: #10B981; color: white; font-weight: bold; padding: 6px 16px; border-radius: 4px;"
        )
        self.btn_confirm.clicked.connect(self._on_confirm_clicked)
        bottom.addWidget(self.btn_confirm)
        lay.addLayout(bottom)

    def _populate_rows(self) -> None:
        self.table.setSortingEnabled(False)
        self.table.setRowCount(0)
        for row_data in self._rows:
            code = str(row_data.get("code") or "").strip().upper()
            if not code:
                continue
            r = self.table.rowCount()
            self.table.insertRow(r)

            chk = QCheckBox()
            chk.setChecked(code in self._preselected)
            chk.toggled.connect(self._update_selected_counter)
            chk_host = QWidget()
            chk_lay = QHBoxLayout(chk_host)
            chk_lay.setContentsMargins(0, 0, 0, 0)
            chk_lay.setAlignment(Qt.AlignmentFlag.AlignCenter)
            chk_lay.addWidget(chk)
            self.table.setCellWidget(r, 0, chk_host)
            it_chk = QTableWidgetItem("")
            it_chk.setData(Qt.ItemDataRole.UserRole, code)
            self.table.setItem(r, 0, it_chk)

            it_code = QTableWidgetItem(code)
            it_code.setData(Qt.ItemDataRole.UserRole, row_data)
            it_code.setFont(QFont("Calibri", 10, QFont.Weight.Bold))
            self.table.setItem(r, 1, it_code)

            it_mod = QTableWidgetItem(str(row_data.get("model") or ""))
            it_mod.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
            self.table.setItem(r, 2, it_mod)

            has_plm = bool(row_data.get("has_plm"))
            it_plm = QTableWidgetItem("✓" if has_plm else "✗")
            it_plm.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
            it_plm.setForeground(QColor("#059669" if has_plm else "#DC2626"))
            self.table.setItem(r, 3, it_plm)

            has_r3 = bool(row_data.get("has_r3"))
            it_r3 = QTableWidgetItem("✓" if has_r3 else "✗")
            it_r3.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
            it_r3.setForeground(QColor("#059669" if has_r3 else "#DC2626"))
            self.table.setItem(r, 4, it_r3)

            cttt_txt = str(row_data.get("cttt_text") or "-")
            it_cttt = QTableWidgetItem(cttt_txt)
            it_cttt.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
            self.table.setItem(r, 5, it_cttt)

            bom_txt = str(
                row_data.get("bom_text")
                or (
                    t("leader.picker_dlg.bom_exists")
                    if row_data.get("has_bom")
                    else t("leader.picker_dlg.bom_missing")
                )
            )
            it_bom = QTableWidgetItem(bom_txt)
            it_bom.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
            it_bom.setForeground(QColor("#059669" if row_data.get("has_bom") else "#D97706"))
            self.table.setItem(r, 6, it_bom)

        # Preserve initial priority order without Qt silently sorting Column 0
        self.table.horizontalHeader().setSortIndicator(-1, Qt.SortOrder.AscendingOrder)
        self.table.setSortingEnabled(True)
        self._update_selected_counter()

    def _row_checkbox(self, r: int) -> QCheckBox | None:
        w = self.table.cellWidget(r, 0)
        return w.findChild(QCheckBox) if w is not None else None

    def _apply_search_filter(self, text: str = "") -> None:
        q = (text or "").strip().lower()
        for r in range(self.table.rowCount()):
            it_c = self.table.item(r, 1)
            it_m = self.table.item(r, 2)
            c_txt = it_c.text().lower() if it_c else ""
            m_txt = it_m.text().lower() if it_m else ""
            self.table.setRowHidden(r, bool(q and q not in c_txt and q not in m_txt))

    def _bulk_set_checked(self, predicate: Callable[[dict[str, Any]], bool], *, visible_only: bool = True) -> None:
        for r in range(self.table.rowCount()):
            if visible_only and self.table.isRowHidden(r):
                continue
            it_c = self.table.item(r, 1)
            row_data = it_c.data(Qt.ItemDataRole.UserRole) if it_c else {}
            chk = self._row_checkbox(r)
            if chk is not None:
                chk.blockSignals(True)
                chk.setChecked(bool(predicate(row_data if isinstance(row_data, dict) else {})))
                chk.blockSignals(False)
        self._update_selected_counter()

    def _apply_pasted_codes(self) -> None:
        raw = self.edit_paste_codes.text() or ""
        tokens_list = [tok.strip().upper() for tok in re.split(r"[\s,;|\t]+", raw) if tok.strip()]
        if not tokens_list:
            return
        wanted = set(tokens_list)
        matched: set[str] = set()
        for r in range(self.table.rowCount()):
            it_c = self.table.item(r, 1)
            code = it_c.text().strip().upper() if it_c else ""
            chk = self._row_checkbox(r)
            is_hit = code in wanted
            if is_hit:
                matched.add(code)
            if chk is not None:
                chk.blockSignals(True)
                chk.setChecked(is_hit)
                chk.blockSignals(False)
        missing = sorted(wanted - matched)
        if missing:
            self.lbl_paste_feedback.setText(
                t(
                    "leader.picker_dlg.paste_partial",
                    matched=len(matched),
                    missing=", ".join(missing[:8]) + (f" (+{len(missing) - 8})" if len(missing) > 8 else ""),
                )
            )
            self.lbl_paste_feedback.setStyleSheet("font-size: 11px; color: #D97706;")
        else:
            self.lbl_paste_feedback.setText(t("leader.picker_dlg.paste_ok", matched=len(matched)))
            self.lbl_paste_feedback.setStyleSheet("font-size: 11px; color: #059669;")
        self.lbl_paste_feedback.setVisible(True)
        self._update_selected_counter()

    def _update_selected_counter(self) -> None:
        sel = self.get_checked_codes()
        total = self.table.rowCount()
        self.lbl_count.setText(t("leader.step4.lbl_selected_count", selected=len(sel), total=total))

    def get_checked_codes(self) -> list[str]:
        out: list[str] = []
        for r in range(self.table.rowCount()):
            chk = self._row_checkbox(r)
            if chk is not None and chk.isChecked():
                it_c = self.table.item(r, 1)
                if it_c and it_c.text().strip():
                    out.append(it_c.text().strip().upper())
        return out

    def _on_confirm_clicked(self) -> None:
        chosen = self.get_checked_codes()
        if not chosen:
            QMessageBox.warning(self, t("common.warning"), t("leader.picker_dlg.msg_none_selected"))
            return
        self._selected_result = chosen
        self.accept()

    def selected_codes(self) -> list[str]:
        return list(self._selected_result)


class BomKanbanCardWidget(QFrame):
    """Interactive Kanban card representing a single machine BOM in Step 4."""

    checked_changed = pyqtSignal(str, bool)
    card_clicked = pyqtSignal(str)
    open_bom_requested = pyqtSignal(str)
    quick_inspect_requested = pyqtSignal(str)
    open_folder_requested = pyqtSignal(str)
    generate_bom_requested = pyqtSignal(str)

    def __init__(
        self,
        status: MachineKanbanStatus,
        is_checked: bool = False,
        is_active: bool = False,
        show_model_badge: bool = False,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self.status = status
        self._is_active = is_active
        self._show_model_badge = show_model_badge
        self.setCursor(Qt.CursorShape.PointingHandCursor)

        lay = QVBoxLayout(self)
        lay.setContentsMargins(8, 6, 8, 6)
        lay.setSpacing(3)

        top_row = QHBoxLayout()
        top_row.setSpacing(6)

        title_txt = (
            f"{status.machine_code}  [{status.model_name}]"
            if show_model_badge and status.model_name
            else status.machine_code
        )
        self.chk_select = QCheckBox(title_txt)
        self.chk_select.setFont(QFont("Calibri", 10, QFont.Weight.Bold))
        self.chk_select.setChecked(is_checked)
        self.chk_select.toggled.connect(
            lambda checked, code=status.machine_code: self.checked_changed.emit(code, checked)
        )
        top_row.addWidget(self.chk_select)
        top_row.addStretch()

        self.btn_card_generate_bom = QPushButton(t("leader.step4.card_btn_generate_bom"))
        self.btn_card_generate_bom.setStyleSheet(
            "background-color: #10B981; color: white; font-weight: bold; padding: 2px 7px; font-size: 11px; border-radius: 3px;"
        )
        self.btn_card_generate_bom.setToolTip(t("leader.step4.tip_card_generate_bom"))
        self.btn_card_generate_bom.setVisible(not status.has_master_bom)
        self.btn_card_generate_bom.clicked.connect(
            lambda _=False, code=status.machine_code: self.generate_bom_requested.emit(code)
        )
        top_row.addWidget(self.btn_card_generate_bom)

        self.btn_card_open_bom = QPushButton(t("leader.step4.card_btn_open_bom"))
        self.btn_card_open_bom.setStyleSheet("padding: 2px 6px; font-size: 11px;")
        self.btn_card_open_bom.setVisible(status.has_master_bom)
        self.btn_card_open_bom.clicked.connect(
            lambda _=False, code=status.machine_code: self.open_bom_requested.emit(code)
        )
        top_row.addWidget(self.btn_card_open_bom)

        self.btn_card_quick_view = QPushButton(t("leader.step4.card_btn_quick_view"))
        self.btn_card_quick_view.setStyleSheet(
            "background-color: #0284C7; color: white; font-weight: bold; padding: 2px 6px; font-size: 11px; border-radius: 3px;"
        )
        self.btn_card_quick_view.setVisible(status.has_master_bom)
        self.btn_card_quick_view.clicked.connect(
            lambda _=False, code=status.machine_code: self.quick_inspect_requested.emit(code)
        )
        top_row.addWidget(self.btn_card_quick_view)

        self.btn_card_open_folder = QPushButton(t("leader.step4.card_btn_open_folder"))
        self.btn_card_open_folder.setStyleSheet("padding: 2px 6px; font-size: 11px;")
        self.btn_card_open_folder.clicked.connect(
            lambda _=False, code=status.machine_code: self.open_folder_requested.emit(code)
        )
        top_row.addWidget(self.btn_card_open_folder)
        lay.addLayout(top_row)

        if status.has_master_bom:
            meta_txt = t(
                "leader.step4.card_meta_created",
                size=status.bom_size_kb,
                mtime=status.bom_mtime_str or "-",
                pt=status.member_count,
            )
        else:
            meta_txt = t(
                "leader.step4.card_meta_pending",
                plm="✓" if status.has_plm else "✗",
                r3="✓" if status.has_r3 else "✗",
                pt=status.member_count,
            )
        self.lbl_meta = QLabel(meta_txt)
        self.lbl_meta.setStyleSheet("font-size: 11px; color: #64748B;")
        lay.addWidget(self.lbl_meta)

        self.set_active_highlight(is_active)

    def retranslate_labels(self) -> None:
        """Update visible card labels from cached ``self.status`` (ZERO disk/SMB I/O)."""
        if hasattr(self, "btn_card_generate_bom"):
            self.btn_card_generate_bom.setText(t("leader.step4.card_btn_generate_bom"))
            self.btn_card_generate_bom.setToolTip(t("leader.step4.tip_card_generate_bom"))
        self.btn_card_open_bom.setText(t("leader.step4.card_btn_open_bom"))
        self.btn_card_quick_view.setText(t("leader.step4.card_btn_quick_view"))
        self.btn_card_open_folder.setText(t("leader.step4.card_btn_open_folder"))
        st = self.status
        if st.has_master_bom:
            meta_txt = t(
                "leader.step4.card_meta_created",
                size=st.bom_size_kb,
                mtime=st.bom_mtime_str or "-",
                pt=st.member_count,
            )
        else:
            meta_txt = t(
                "leader.step4.card_meta_pending",
                plm="✓" if st.has_plm else "✗",
                r3="✓" if st.has_r3 else "✗",
                pt=st.member_count,
            )
        self.lbl_meta.setText(meta_txt)

    def set_active_highlight(self, is_active: bool) -> None:
        self._is_active = is_active
        is_dark = get_theme_manager().is_dark()
        if is_active:
            bg = "#1E3A5F" if is_dark else "#EFF6FF"
            border = "2px solid #0078D4"
        else:
            bg = "#1E293B" if is_dark else "#FFFFFF"
            border = "1px solid #334155" if is_dark else "1px solid #CBD5E1"
        self.setStyleSheet(
            f"BomKanbanCardWidget {{ background-color: {bg}; border: {border}; border-radius: 6px; }}"
        )

    def mousePressEvent(self, event: Any) -> None:
        self.card_clicked.emit(self.status.machine_code)
        super().mousePressEvent(event)


class KPICardWidget(QFrame):
    """Compact KPI metric card adhering to Data-Dense Enterprise Dashboard standard."""

    def __init__(
        self,
        title: str,
        initial_value: str = "0",
        subtitle: str = "",
        icon_name: str | None = None,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self.setObjectName("kpi_card")
        self.setFrameShape(QFrame.Shape.StyledPanel)
        self.setMinimumHeight(56)
        self.setMaximumHeight(62)
        self._icon_name = icon_name

        layout = QHBoxLayout(self)
        layout.setContentsMargins(8, 4, 8, 4)
        layout.setSpacing(6)

        self.icon_label = QLabel(self)
        self.icon_label.setFixedSize(22, 22)
        self.icon_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        layout.addWidget(self.icon_label)

        text_layout = QVBoxLayout()
        text_layout.setContentsMargins(0, 0, 0, 0)
        text_layout.setSpacing(1)

        self.title_label = QLabel(title, self)
        self.title_label.setFont(QFont("Segoe UI", 9, QFont.Weight.Medium))
        text_layout.addWidget(self.title_label)

        self.value_label = QLabel(initial_value, self)
        self.value_label.setFont(QFont("Segoe UI", 12, QFont.Weight.Bold))
        text_layout.addWidget(self.value_label)

        if subtitle:
            self.subtitle_label = QLabel(subtitle, self)
            self.subtitle_label.setFont(QFont("Segoe UI", 8))
            text_layout.addWidget(self.subtitle_label)
        else:
            self.subtitle_label = None

        layout.addLayout(text_layout)
        layout.addStretch()

        self.update_theme()

    def update_theme(self, is_dark: bool | None = None) -> None:
        """Dynamically style KPI card according to theme mode."""
        if is_dark is None:
            is_dark = get_theme_manager().is_dark()
        if is_dark:
            self.setStyleSheet(
                "QFrame#kpi_card {"
                "  background-color: #1A2436;"
                "  border: 1px solid #2A374A;"
                "  border-radius: 6px;"
                "  padding: 1px 4px;"
                "}"
            )
            self.title_label.setStyleSheet("color: #94A3B8; font-size: 11px; font-weight: 600; margin: 0; padding: 0;")
            self.value_label.setStyleSheet("color: #F8FAFC; font-size: 15px; font-weight: bold; margin: 0; padding: 0;")
            if self.subtitle_label:
                self.subtitle_label.setStyleSheet("color: #64748B; font-size: 10px; margin: 0; padding: 0;")
            if self._icon_name:
                pix = get_theme_manager().get_styled_icon(self._icon_name, color="#60A5FA").pixmap(22, 22)
                self.icon_label.setPixmap(pix)
        else:
            self.setStyleSheet(
                "QFrame#kpi_card {"
                "  background-color: #FFFFFF;"
                "  border: 1px solid #CBD5E1;"
                "  border-radius: 6px;"
                "  padding: 1px 4px;"
                "}"
            )
            self.title_label.setStyleSheet("color: #475569; font-size: 11px; font-weight: 600; margin: 0; padding: 0;")
            self.value_label.setStyleSheet("color: #0F172A; font-size: 15px; font-weight: bold; margin: 0; padding: 0;")
            if self.subtitle_label:
                self.subtitle_label.setStyleSheet("color: #64748B; font-size: 10px; margin: 0; padding: 0;")
            if self._icon_name:
                pix = get_theme_manager().get_styled_icon(self._icon_name, color="#2563EB").pixmap(22, 22)
                self.icon_label.setPixmap(pix)

    def set_value(self, val: str) -> None:
        self.value_label.setText(val)

    def set_texts(self, title: str, subtitle: str = "") -> None:
        self.title_label.setText(title)
        if self.subtitle_label and subtitle:
            self.subtitle_label.setText(subtitle)
