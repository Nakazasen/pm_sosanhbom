"""Interactive Quick-View Dialog for Sheet 'CTTT_Total' and Member Over/Under-Entry Inspection.

Reads BOM_<MachineCode>.xlsm in read-only mode (via CtttTotalAnalyzer) without launching
Excel or locking shared LAN workbooks. Supports:
- Live CTTT vs SAP R3 vs active PLM reconciliation preview.
- Per-member over/under/missing-zero attribution via BOM Unit ownership learning.
- Side-by-side CTTT line-item and R3/PLM Unit drill-down per part code.
- Inline editing and write-back of Sheet 'CTTT_Total' Column K explanations into BOM_*.xlsm.
- Member scorecard, 1-click Tab-1 filtering, clipboard reminder copy, and Excel export.
"""

from __future__ import annotations

import datetime
import logging
import os
from pathlib import Path
import subprocess
from typing import Any

from PyQt6.QtCore import Qt, QThread, pyqtSignal
from PyQt6.QtGui import QColor, QFont
from PyQt6.QtWidgets import (
    QAbstractItemView,
    QApplication,
    QCheckBox,
    QComboBox,
    QDialog,
    QFileDialog,
    QFrame,
    QGroupBox,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QMessageBox,
    QPushButton,
    QSplitter,
    QTableWidget,
    QTableWidgetItem,
    QTabWidget,
    QVBoxLayout,
    QWidget,
)

from src.core.cttt_total_analyzer import (
    CtttColKWriteResult,
    CtttTotalAnalysisReport,
    CtttTotalPartRow,
    MemberDiscrepancySummary,
    UNASSIGNED_MEMBER_KEY,
    UNKNOWN_SHARED_MEMBER_KEY,
    analyze_bom_cttt_total,
    export_cttt_total_analysis_to_excel,
    recompute_report_explanation_stats,
    save_cttt_total_explanations_to_bom,
)
from src.gui.styles import (
    apply_smart_dialog_geometry,
    auto_fit_table_columns,
    ensure_window_fits_screen,
    get_theme_manager,
    setup_interactive_table,
)
from src.core.path_utils import safe_dialog_start_dir
from src.ui.i18n import get_i18n, sanitize_error_for_user, t

logger = logging.getLogger(__name__)

from collections import OrderedDict

_REPORT_CACHE_MAX_SIZE = 8
_REPORT_CACHE: OrderedDict[tuple[str, float, int, str], CtttTotalAnalysisReport] = OrderedDict()


def _report_cache_put(key: tuple[str, float, int, str], report: CtttTotalAnalysisReport) -> None:
    _REPORT_CACHE[key] = report
    _REPORT_CACHE.move_to_end(key)
    while len(_REPORT_CACHE) > _REPORT_CACHE_MAX_SIZE:
        _REPORT_CACHE.popitem(last=False)


from src.gui.styles.widgets import NumericTableItem as _NumericTableItem


def _fmt_num(val: float | None) -> str:
    if val is None:
        return "#N/A"
    if abs(val - round(val)) < 1e-6:
        return str(int(round(val)))
    return f"{val:.2f}".rstrip("0").rstrip(".")


def _fmt_signed(val: float | None) -> str:
    if val is None:
        return "#N/A"
    if abs(val) < 1e-6:
        return "0"
    sign = "+" if val > 0 else "-"
    return f"{sign}{_fmt_num(abs(val))}"


class CtttTotalLoadWorker(QThread):
    """Background worker loading and analyzing a BOM workbook without freezing the UI."""

    finished_ok = pyqtSignal(object)
    failed = pyqtSignal(str)

    def __init__(
        self,
        bom_path: Path,
        reference_mode: str = "both",
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self.bom_path = Path(bom_path)
        self.reference_mode = reference_mode

    def run(self) -> None:
        try:
            report = analyze_bom_cttt_total(self.bom_path, reference_mode=self.reference_mode)
            self.finished_ok.emit(report)
        except Exception as exc:
            logger.error("Failed to analyze CTTT_Total from %s: %s", self.bom_path, exc)
            self.failed.emit(sanitize_error_for_user(exc))


class CtttColKSaveWorker(QThread):
    """Background worker writing edited Column K explanations back to BOM workbook."""

    finished_ok = pyqtSignal(object)
    failed = pyqtSignal(str)

    def __init__(
        self,
        bom_path: Path,
        updates: dict[str, str],
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self.bom_path = Path(bom_path)
        self.updates = dict(updates)

    def run(self) -> None:
        try:
            result = save_cttt_total_explanations_to_bom(self.bom_path, self.updates)
            self.finished_ok.emit(result)
        except Exception as exc:
            logger.error("Failed to save Col K explanations to %s: %s", self.bom_path, exc)
            self.failed.emit(sanitize_error_for_user(exc))


class _ClickableKpiCard(QFrame):
    """Compact clickable KPI badge card for quick filtering."""

    clicked = pyqtSignal(str)

    def __init__(
        self,
        filter_key: str,
        title: str,
        accent_hex: str,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self.filter_key = filter_key
        self.accent_hex = accent_hex
        self.setObjectName("quick_kpi_card")
        self.setCursor(Qt.CursorShape.PointingHandCursor)

        lay = QVBoxLayout(self)
        lay.setContentsMargins(10, 6, 10, 6)
        lay.setSpacing(2)

        self.lbl_title = QLabel(title)
        self.lbl_title.setFont(QFont("Calibri", 9, QFont.Weight.Bold))
        lay.addWidget(self.lbl_title)

        self.lbl_value = QLabel("0")
        self.lbl_value.setFont(QFont("Calibri", 15, QFont.Weight.Bold))
        self.lbl_value.setStyleSheet(f"color: {accent_hex};")
        lay.addWidget(self.lbl_value)

    def set_value(self, value_text: str) -> None:
        self.lbl_value.setText(value_text)

    def set_title(self, title_text: str) -> None:
        self.lbl_title.setText(title_text)

    def mousePressEvent(self, event: Any) -> None:
        self.clicked.emit(self.filter_key)
        super().mousePressEvent(event)


class CtttTotalQuickViewDialog(QDialog):
    """Interactive viewer & Column K explanation editor for CTTT_Total discrepancies."""

    col_k_saved = pyqtSignal(object)

    def __init__(
        self,
        bom_path: Path | str | None = None,
        machine_bom_map: dict[str, Path] | None = None,
        initial_machine: str | None = None,
        initial_member_filter: str | None = None,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self.setWindowTitle(t("cttt_quick_view.title"))
        self.setAttribute(Qt.WidgetAttribute.WA_StyledBackground, True)
        self.setAutoFillBackground(True)

        self.machine_bom_map: dict[str, Path] = {
            str(k): Path(v) for k, v in (machine_bom_map or {}).items() if v
        }
        self.bom_path: Path | None = Path(bom_path) if bom_path else None
        if self.bom_path is None and initial_machine and initial_machine in self.machine_bom_map:
            self.bom_path = self.machine_bom_map[initial_machine]
        elif self.bom_path is None and self.machine_bom_map:
            first_code = next(iter(self.machine_bom_map))
            self.bom_path = self.machine_bom_map[first_code]

        self._initial_machine = initial_machine or ""
        self._pending_member_filter = (initial_member_filter or "").strip()
        self.report: CtttTotalAnalysisReport | None = None
        self._filtered_rows: list[CtttTotalPartRow] = []
        self._worker: CtttTotalLoadWorker | None = None
        self._save_worker: CtttColKSaveWorker | None = None
        self._pending_col_k_edits: dict[str, str] = {}
        self._rendering_parts_table: bool = False
        self._rendering_member_parts_table: bool = False
        self._is_loading_report: bool = False
        self._is_saving_col_k: bool = False
        self._prev_machine_index: int = -1

        self._init_ui()
        self._apply_theme()
        apply_smart_dialog_geometry(
            self,
            ideal_w=1220,
            ideal_h=740,
            min_w=860,
            min_h=480,
            max_w_ratio=0.95,
            max_h_ratio=0.90,
            margin_bottom=20,
        )
        get_i18n().subscribe(self.retranslate_ui)
        get_theme_manager().theme_changed.connect(self._on_theme_changed)

        self._populate_machine_combo()
        if self.bom_path and self.bom_path.exists():
            self.load_workbook(self.bom_path)

    def showEvent(self, event: Any) -> None:
        super().showEvent(event)
        ensure_window_fits_screen(self, margin_bottom=20)

    def reject(self) -> None:
        self.close()

    def _cleanup_resources(self) -> None:
        from src.gui.async_scan import detach_running_qthread

        self._load_generation = getattr(self, "_load_generation", 0) + 1
        for attr, wait_ms, sig_names in (
            ("_worker", 800, ("finished_ok", "failed")),
            ("_save_worker", 2500, ("finished_ok", "failed")),
        ):
            wk = getattr(self, attr, None)
            if wk is not None:
                setattr(self, attr, None)
                sigs = [getattr(wk, s) for s in sig_names if hasattr(wk, s)]
                detach_running_qthread(wk, wait_ms=wait_ms, signals=sigs)
        try:
            get_theme_manager().theme_changed.disconnect(self._on_theme_changed)
        except Exception:
            pass
        try:
            get_i18n().unsubscribe(self.retranslate_ui)
        except Exception:
            pass

    def closeEvent(self, event: Any) -> None:
        if not self._confirm_discard_pending_edits():
            event.ignore()
            return
        self._cleanup_resources()
        super().closeEvent(event)

    def done(self, result: int) -> None:
        self._cleanup_resources()
        super().done(result)

    def _init_ui(self) -> None:
        main_layout = QVBoxLayout(self)
        main_layout.setContentsMargins(10, 10, 10, 10)
        main_layout.setSpacing(8)

        # 1. Header Banner & File/Machine Controls
        self.header_frame = QFrame()
        self.header_frame.setObjectName("dialog_header_frame")
        header_vbox = QVBoxLayout(self.header_frame)
        header_vbox.setContentsMargins(12, 8, 12, 8)
        header_vbox.setSpacing(6)

        row_top = QHBoxLayout()
        row_top.setSpacing(8)

        icon_lbl = QLabel()
        icon_lbl.setPixmap(get_theme_manager().get_styled_icon("file-spreadsheet").pixmap(24, 24))
        row_top.addWidget(icon_lbl)

        title_vbox = QVBoxLayout()
        title_vbox.setSpacing(1)
        self.title_lbl = QLabel(t("cttt_quick_view.header_title"))
        self.title_lbl.setFont(QFont("Calibri", 12, QFont.Weight.Bold))
        title_vbox.addWidget(self.title_lbl)

        self.sub_lbl = QLabel(t("cttt_quick_view.header_subtitle"))
        self.sub_lbl.setFont(QFont("Calibri", 9))
        title_vbox.addWidget(self.sub_lbl)
        row_top.addLayout(title_vbox, 1)

        self.lbl_ref_mode = QLabel(t("cttt_quick_view.lbl_ref_mode"))
        row_top.addWidget(self.lbl_ref_mode)
        self.combo_ref_mode = QComboBox()
        self.combo_ref_mode.addItem(t("cttt_quick_view.ref_both"), "both")
        self.combo_ref_mode.addItem(t("cttt_quick_view.ref_r3"), "r3")
        self.combo_ref_mode.addItem(t("cttt_quick_view.ref_plm"), "plm")
        self.combo_ref_mode.currentIndexChanged.connect(self._on_ref_mode_changed)
        row_top.addWidget(self.combo_ref_mode)
        header_vbox.addLayout(row_top)

        row_src = QHBoxLayout()
        row_src.setSpacing(6)

        self.lbl_machine = QLabel(t("cttt_quick_view.lbl_machine"))
        row_src.addWidget(self.lbl_machine)
        self.combo_machine = QComboBox()
        self.combo_machine.setMinimumWidth(150)
        self.combo_machine.currentIndexChanged.connect(self._on_machine_combo_changed)
        row_src.addWidget(self.combo_machine)

        self.lbl_file_info = QLabel(t("cttt_quick_view.lbl_no_file"))
        self.lbl_file_info.setFont(QFont("Calibri", 9))
        row_src.addWidget(self.lbl_file_info, 1)

        self.btn_browse_bom = QPushButton(t("cttt_quick_view.btn_browse_bom"))
        self.btn_browse_bom.setIcon(get_theme_manager().get_styled_icon("folder"))
        self.btn_browse_bom.clicked.connect(self._on_browse_bom)
        row_src.addWidget(self.btn_browse_bom)

        self.btn_reload = QPushButton(t("cttt_quick_view.btn_reload"))
        self.btn_reload.setIcon(get_theme_manager().get_styled_icon("refresh"))
        self.btn_reload.clicked.connect(self._on_reload_clicked)
        row_src.addWidget(self.btn_reload)

        self.btn_export_excel = QPushButton(t("cttt_quick_view.btn_export_excel"))
        self.btn_export_excel.setIcon(get_theme_manager().get_styled_icon("download", color="#FFFFFF"))
        self.btn_export_excel.setStyleSheet(
            "background-color: #059669; color: white; font-weight: bold; border-radius: 4px; padding: 5px 10px;"
        )
        self.btn_export_excel.clicked.connect(self._on_export_excel)
        row_src.addWidget(self.btn_export_excel)

        self.btn_open_excel = QPushButton(t("cttt_quick_view.btn_open_excel"))
        self.btn_open_excel.setIcon(get_theme_manager().get_styled_icon("file-spreadsheet"))
        self.btn_open_excel.clicked.connect(self._on_open_in_excel)
        row_src.addWidget(self.btn_open_excel)
        header_vbox.addLayout(row_src)

        main_layout.addWidget(self.header_frame, 0)

        # 2. 6-Card KPI Strip
        kpi_row = QHBoxLayout()
        kpi_row.setSpacing(6)
        self.kpi_total = _ClickableKpiCard("all_cttt", t("cttt_quick_view.kpi_total"), "#2563EB", self)
        self.kpi_ok = _ClickableKpiCard("ok_only", t("cttt_quick_view.kpi_ok"), "#10B981", self)
        self.kpi_ng = _ClickableKpiCard("ng_only", t("cttt_quick_view.kpi_ng"), "#EF4444", self)
        self.kpi_over = _ClickableKpiCard("over", t("cttt_quick_view.kpi_over"), "#D97706", self)
        self.kpi_under = _ClickableKpiCard("under", t("cttt_quick_view.kpi_under"), "#0284C7", self)
        self.kpi_unexplained = _ClickableKpiCard("unexplained", t("cttt_quick_view.kpi_unexplained"), "#DC2626", self)
        self._kpi_cards = [
            self.kpi_total,
            self.kpi_ok,
            self.kpi_ng,
            self.kpi_over,
            self.kpi_under,
            self.kpi_unexplained,
        ]
        for card in self._kpi_cards:
            card.clicked.connect(self._on_kpi_card_clicked)
            kpi_row.addWidget(card, 1)
        main_layout.addLayout(kpi_row, 0)

        # 3. Main Tab Widget
        self.main_tabs = QTabWidget()
        self.main_tabs.currentChanged.connect(self._on_main_tab_changed)

        # --- TAB 1: CTTT_Total Discrepancies + Parallel Drill-Down ---
        tab1 = QWidget()
        t1_lay = QVBoxLayout(tab1)
        t1_lay.setContentsMargins(6, 6, 6, 6)
        t1_lay.setSpacing(6)

        filter_bar = QHBoxLayout()
        filter_bar.setSpacing(6)

        self.txt_search = QLineEdit()
        self.txt_search.setClearButtonEnabled(True)
        self.txt_search.setPlaceholderText(t("cttt_quick_view.ph_search"))
        self.txt_search.textChanged.connect(self._apply_part_filters)
        filter_bar.addWidget(self.txt_search, 2)

        self.lbl_status_filter = QLabel(t("cttt_quick_view.lbl_status_filter"))
        filter_bar.addWidget(self.lbl_status_filter)
        self.combo_status_filter = QComboBox()
        self._populate_status_filter_options()
        self.combo_status_filter.currentIndexChanged.connect(self._apply_part_filters)
        filter_bar.addWidget(self.combo_status_filter, 1)

        self.lbl_member_filter = QLabel(t("cttt_quick_view.lbl_member_filter"))
        filter_bar.addWidget(self.lbl_member_filter)
        self.combo_member_filter = QComboBox()
        self.combo_member_filter.addItem(t("cttt_quick_view.filter_all_members"), "__ALL__")
        self.combo_member_filter.currentIndexChanged.connect(self._apply_part_filters)
        filter_bar.addWidget(self.combo_member_filter, 1)

        self.chk_unexplained_only = QCheckBox(t("cttt_quick_view.chk_unexplained_only"))
        self.chk_unexplained_only.toggled.connect(self._apply_part_filters)
        filter_bar.addWidget(self.chk_unexplained_only)

        self.lbl_shown_count = QLabel(t("cttt_quick_view.lbl_shown_count", shown=0, total=0))
        self.lbl_shown_count.setFont(QFont("Calibri", 9, QFont.Weight.Bold))
        filter_bar.addWidget(self.lbl_shown_count)
        t1_lay.addLayout(filter_bar)

        t1_splitter = QSplitter(Qt.Orientation.Vertical)

        # Parts Table (12 cols)
        self.parts_table = QTableWidget(0, 12)
        self.parts_table.setHorizontalHeaderLabels([
            t("cttt_quick_view.col_part_code"),
            t("cttt_quick_view.col_part_name"),
            t("cttt_quick_view.col_sl_cttt"),
            t("cttt_quick_view.col_sl_r3"),
            t("cttt_quick_view.col_diff_r3"),
            t("cttt_quick_view.col_sl_plm"),
            t("cttt_quick_view.col_diff_plm"),
            t("cttt_quick_view.col_check"),
            t("cttt_quick_view.col_type"),
            t("cttt_quick_view.col_attr_members"),
            t("cttt_quick_view.col_all_members"),
            t("cttt_quick_view.col_explanation"),
        ])
        setup_interactive_table(
            self.parts_table,
            default_widths={
                0: 115, 1: 195, 2: 75, 3: 75, 4: 70, 5: 75,
                6: 70, 7: 65, 8: 120, 9: 210, 10: 185, 11: 185,
            },
            min_widths={
                0: 95, 1: 120, 2: 60, 3: 60, 4: 58, 5: 60,
                6: 58, 7: 55, 8: 95, 9: 140, 10: 130, 11: 120,
            },
            stretch_cols=[1, 9, 11],
        )
        self.parts_table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.parts_table.setSelectionMode(QAbstractItemView.SelectionMode.SingleSelection)
        self.parts_table.setEditTriggers(
            QAbstractItemView.EditTrigger.DoubleClicked | QAbstractItemView.EditTrigger.EditKeyPressed
        )
        self.parts_table.setAlternatingRowColors(True)
        self.parts_table.verticalHeader().setDefaultSectionSize(28)
        self.parts_table.itemSelectionChanged.connect(self._on_part_row_selected)
        self.parts_table.itemChanged.connect(self._on_part_item_changed)
        self.parts_table.horizontalHeader().setSortIndicator(-1, Qt.SortOrder.AscendingOrder)
        t1_splitter.addWidget(self.parts_table)

        # Drill-down bottom splitter
        drill_widget = QWidget()
        drill_lay = QHBoxLayout(drill_widget)
        drill_lay.setContentsMargins(0, 0, 0, 0)
        drill_lay.setSpacing(6)

        self.grp_drill_cttt = QGroupBox(t("cttt_quick_view.grp_drill_cttt"))
        g_cttt_lay = QVBoxLayout(self.grp_drill_cttt)
        g_cttt_lay.setContentsMargins(6, 6, 6, 6)
        self.cttt_detail_table = QTableWidget(0, 5)
        self.cttt_detail_table.setHorizontalHeaderLabels([
            t("cttt_quick_view.dcol_member"),
            t("cttt_quick_view.dcol_sub"),
            t("cttt_quick_view.dcol_page"),
            t("cttt_quick_view.dcol_qty"),
            t("cttt_quick_view.dcol_exp"),
        ])
        setup_interactive_table(
            self.cttt_detail_table,
            default_widths={0: 145, 1: 155, 2: 80, 3: 65, 4: 140},
            stretch_cols=[1, 4],
        )
        self.cttt_detail_table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.cttt_detail_table.setAlternatingRowColors(True)
        self.cttt_detail_table.verticalHeader().setDefaultSectionSize(26)
        g_cttt_lay.addWidget(self.cttt_detail_table)
        drill_lay.addWidget(self.grp_drill_cttt, 1)

        self.grp_drill_ref = QGroupBox(t("cttt_quick_view.grp_drill_ref"))
        g_ref_lay = QVBoxLayout(self.grp_drill_ref)
        g_ref_lay.setContentsMargins(6, 6, 6, 6)
        self.ref_detail_table = QTableWidget(0, 5)
        self.ref_detail_table.setHorizontalHeaderLabels([
            t("cttt_quick_view.rcol_source"),
            t("cttt_quick_view.rcol_unit"),
            t("cttt_quick_view.rcol_qty"),
            t("cttt_quick_view.rcol_owner"),
            t("cttt_quick_view.rcol_confidence"),
        ])
        setup_interactive_table(
            self.ref_detail_table,
            default_widths={0: 60, 1: 210, 2: 70, 3: 145, 4: 95},
            stretch_cols=[1],
        )
        self.ref_detail_table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.ref_detail_table.setAlternatingRowColors(True)
        self.ref_detail_table.verticalHeader().setDefaultSectionSize(26)
        g_ref_lay.addWidget(self.ref_detail_table)
        drill_lay.addWidget(self.grp_drill_ref, 1)

        t1_splitter.addWidget(drill_widget)
        t1_splitter.setStretchFactor(0, 3)
        t1_splitter.setStretchFactor(1, 2)
        t1_splitter.setSizes([380, 210])
        t1_lay.addWidget(t1_splitter, 1)

        self.main_tabs.addTab(tab1, t("cttt_quick_view.tab_parts"))

        # --- TAB 2: Member Scorecard & Actionable Drill-Down ---
        tab2 = QWidget()
        t2_lay = QVBoxLayout(tab2)
        t2_lay.setContentsMargins(6, 6, 6, 6)
        t2_lay.setSpacing(6)

        t2_splitter = QSplitter(Qt.Orientation.Vertical)

        self.member_table = QTableWidget(0, 10)
        self.member_table.setHorizontalHeaderLabels([
            t("cttt_quick_view.mcol_member"),
            t("cttt_quick_view.mcol_units"),
            t("cttt_quick_view.mcol_total_entered"),
            t("cttt_quick_view.mcol_over_count"),
            t("cttt_quick_view.mcol_over_qty"),
            t("cttt_quick_view.mcol_under_count"),
            t("cttt_quick_view.mcol_under_qty"),
            t("cttt_quick_view.mcol_missing_zero"),
            t("cttt_quick_view.mcol_suspected"),
            t("cttt_quick_view.mcol_unexplained"),
        ])
        setup_interactive_table(
            self.member_table,
            default_widths={
                0: 170, 1: 230, 2: 95, 3: 95, 4: 90,
                5: 95, 6: 90, 7: 110, 8: 110, 9: 105,
            },
            stretch_cols=[1],
        )
        self.member_table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.member_table.setSelectionMode(QAbstractItemView.SelectionMode.SingleSelection)
        self.member_table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.member_table.setAlternatingRowColors(True)
        self.member_table.verticalHeader().setDefaultSectionSize(28)
        self.member_table.itemSelectionChanged.connect(self._on_member_row_selected)
        self.member_table.horizontalHeader().setSortIndicator(-1, Qt.SortOrder.AscendingOrder)
        t2_splitter.addWidget(self.member_table)

        t2_bottom = QWidget()
        t2_bot_lay = QVBoxLayout(t2_bottom)
        t2_bot_lay.setContentsMargins(0, 0, 0, 0)
        t2_bot_lay.setSpacing(6)

        m_act_bar = QHBoxLayout()
        self.lbl_selected_member_hdr = QLabel(t("cttt_quick_view.lbl_selected_member_none"))
        self.lbl_selected_member_hdr.setFont(QFont("Calibri", 10, QFont.Weight.Bold))
        m_act_bar.addWidget(self.lbl_selected_member_hdr, 1)

        self.btn_filter_in_tab1 = QPushButton(t("cttt_quick_view.btn_filter_in_tab1"))
        self.btn_filter_in_tab1.setIcon(get_theme_manager().get_styled_icon("filter"))
        self.btn_filter_in_tab1.clicked.connect(self._on_filter_member_in_tab1)
        m_act_bar.addWidget(self.btn_filter_in_tab1)

        self.btn_copy_reminder = QPushButton(t("cttt_quick_view.btn_copy_reminder"))
        self.btn_copy_reminder.setIcon(get_theme_manager().get_styled_icon("clipboard", color="#FFFFFF"))
        self.btn_copy_reminder.setStyleSheet(
            "background-color: #2563EB; color: white; font-weight: bold; border-radius: 4px; padding: 5px 12px;"
        )
        self.btn_copy_reminder.clicked.connect(self._on_copy_member_reminder)
        m_act_bar.addWidget(self.btn_copy_reminder)
        t2_bot_lay.addLayout(m_act_bar)

        self.member_parts_table = QTableWidget(0, 9)
        self.member_parts_table.setHorizontalHeaderLabels([
            t("cttt_quick_view.mpcol_code"),
            t("cttt_quick_view.mpcol_name"),
            t("cttt_quick_view.mpcol_direction"),
            t("cttt_quick_view.mpcol_actual"),
            t("cttt_quick_view.mpcol_expected"),
            t("cttt_quick_view.mpcol_delta"),
            t("cttt_quick_view.mpcol_confidence"),
            t("cttt_quick_view.mpcol_location"),
            t("cttt_quick_view.mpcol_exp"),
        ])
        setup_interactive_table(
            self.member_parts_table,
            default_widths={0: 115, 1: 190, 2: 115, 3: 75, 4: 75, 5: 80, 6: 115, 7: 220, 8: 165},
            stretch_cols=[1, 7, 8],
        )
        self.member_parts_table.setEditTriggers(
            QAbstractItemView.EditTrigger.DoubleClicked | QAbstractItemView.EditTrigger.EditKeyPressed
        )
        self.member_parts_table.setAlternatingRowColors(True)
        self.member_parts_table.verticalHeader().setDefaultSectionSize(26)
        self.member_parts_table.itemChanged.connect(self._on_member_part_item_changed)
        t2_bot_lay.addWidget(self.member_parts_table, 1)

        t2_splitter.addWidget(t2_bottom)
        t2_splitter.setStretchFactor(0, 2)
        t2_splitter.setStretchFactor(1, 3)
        t2_splitter.setSizes([250, 320])
        t2_lay.addWidget(t2_splitter, 1)

        self.main_tabs.addTab(tab2, t("cttt_quick_view.tab_members"))
        main_layout.addWidget(self.main_tabs, 1)

        # 4. Bottom Status / Save / Close Bar
        self.bottom_frame = QFrame()
        self.bottom_frame.setObjectName("dialog_bottom_frame")
        bot_lay = QHBoxLayout(self.bottom_frame)
        bot_lay.setContentsMargins(10, 6, 10, 6)
        bot_lay.setSpacing(8)
        self.lbl_status_bar = QLabel(t("cttt_quick_view.status_ready"))
        self.lbl_status_bar.setFont(QFont("Calibri", 9))
        bot_lay.addWidget(self.lbl_status_bar, 1)

        self.btn_discard_col_k = QPushButton(t("cttt_quick_view.btn_discard_col_k"))
        self.btn_discard_col_k.setObjectName("btn_discard_col_k")
        self.btn_discard_col_k.setIcon(get_theme_manager().get_styled_icon("rotate-ccw"))
        self.btn_discard_col_k.setVisible(False)
        self.btn_discard_col_k.setEnabled(False)
        self.btn_discard_col_k.clicked.connect(self._on_discard_col_k_clicked)
        bot_lay.addWidget(self.btn_discard_col_k)

        self.btn_save_col_k = QPushButton(t("cttt_quick_view.btn_save_col_k"))
        self.btn_save_col_k.setObjectName("btn_save_col_k")
        self.btn_save_col_k.setFont(QFont("Calibri", 9, QFont.Weight.Bold))
        self.btn_save_col_k.setIcon(get_theme_manager().get_styled_icon("save", color="#FFFFFF"))
        self.btn_save_col_k.setEnabled(False)
        self.btn_save_col_k.clicked.connect(self._on_save_col_k_clicked)
        bot_lay.addWidget(self.btn_save_col_k)

        self.btn_close = QPushButton(t("common.close"))
        self.btn_close.setFont(QFont("Calibri", 9, QFont.Weight.Bold))
        self.btn_close.setStyleSheet("padding: 6px 18px; border-radius: 4px;")
        self.btn_close.clicked.connect(self.close)
        bot_lay.addWidget(self.btn_close)
        main_layout.addWidget(self.bottom_frame, 0)

        for btn in self.findChildren(QPushButton):
            btn.setAutoDefault(False)
            btn.setDefault(False)

    def _populate_status_filter_options(self) -> None:
        prev = self.combo_status_filter.currentData() if self.combo_status_filter.count() > 0 else "ng_only"
        self.combo_status_filter.blockSignals(True)
        self.combo_status_filter.clear()
        options = [
            ("ng_only", t("cttt_quick_view.status_ng_only")),
            ("over", t("cttt_quick_view.status_over")),
            ("under", t("cttt_quick_view.status_under")),
            ("missing_zero", t("cttt_quick_view.status_missing_zero")),
            ("missing_r3", t("cttt_quick_view.status_missing_r3")),
            ("missing_plm", t("cttt_quick_view.status_missing_plm")),
            ("ref_mismatch", t("cttt_quick_view.status_ref_mismatch")),
            ("ok_only", t("cttt_quick_view.status_ok_only")),
            ("all_cttt", t("cttt_quick_view.status_all_cttt")),
            ("all_with_zero", t("cttt_quick_view.status_all_with_zero")),
        ]
        for key, label in options:
            self.combo_status_filter.addItem(label, key)
        idx = self.combo_status_filter.findData(prev or "ng_only")
        self.combo_status_filter.setCurrentIndex(idx if idx >= 0 else 0)
        self.combo_status_filter.blockSignals(False)

    def _on_theme_changed(self, _theme: str) -> None:
        self._apply_theme()
        if self.report is not None:
            self._render_parts_table()
            self._render_member_table()

    def _apply_theme(self) -> None:
        is_dark = get_theme_manager().is_dark()
        palette = self.palette()
        palette.setColor(self.backgroundRole(), QColor("#0B0F17" if is_dark else "#F8FAFC"))
        palette.setColor(self.foregroundRole(), QColor("#F1F5F9" if is_dark else "#0F172A"))
        self.setPalette(palette)

        if is_dark:
            self.title_lbl.setStyleSheet("color: #F1F5F9;")
            self.sub_lbl.setStyleSheet("color: #94A3B8;")
            self.lbl_file_info.setStyleSheet("color: #94A3B8;")
            self.setStyleSheet(
                """
                CtttTotalQuickViewDialog, QDialog { background-color: #0B0F17; color: #F1F5F9; }
                QFrame#dialog_header_frame, QFrame#dialog_bottom_frame, QFrame#quick_kpi_card {
                    background-color: #151D2A;
                    border: 1px solid #2A374A;
                    border-radius: 6px;
                }
                QFrame#quick_kpi_card:hover { border: 1px solid #38BDF8; }
                QGroupBox {
                    font-weight: bold;
                    border: 1px solid #2A374A;
                    border-radius: 6px;
                    margin-top: 6px;
                    padding-top: 10px;
                    color: #E2E8F0;
                    background-color: #111722;
                }
                QGroupBox::title { subcontrol-origin: margin; left: 8px; padding: 0 4px; color: #38BDF8; }
                QLineEdit, QComboBox {
                    background-color: #151D2A; color: #F1F5F9;
                    border: 1px solid #2A374A; border-radius: 4px; padding: 4px 8px;
                }
                QTableWidget {
                    background-color: #151D2A; alternate-background-color: #1A2436;
                    color: #F1F5F9; border: 1px solid #2A374A; gridline-color: #2A374A; border-radius: 4px;
                }
                QTableWidget::item:selected { background-color: #1E3A5F; color: #FFFFFF; }
                QHeaderView::section {
                    background-color: #1A2436; color: #94A3B8; font-weight: bold;
                    border: 1px solid #2A374A; padding: 4px;
                }
                QPushButton {
                    background-color: #1E293B; color: #F1F5F9;
                    border: 1px solid #334155; border-radius: 4px; padding: 5px 10px;
                }
                QPushButton:hover { background-color: #293548; border-color: #475569; }
                QPushButton#btn_discard_col_k {
                    background-color: #1E293B; color: #FBBF24;
                    border: 1px solid #D97706; border-radius: 4px; padding: 6px 12px;
                }
                QPushButton#btn_discard_col_k:hover { background-color: #292524; }
                QPushButton#btn_save_col_k {
                    background-color: #059669; color: #FFFFFF; font-weight: bold;
                    border: 1px solid #047857; border-radius: 4px; padding: 6px 14px;
                }
                QPushButton#btn_save_col_k:hover { background-color: #047857; }
                QPushButton#btn_save_col_k:disabled {
                    background-color: #1E293B; color: #64748B; border: 1px solid #334155;
                }
                QCheckBox { color: #F1F5F9; }
                """
            )
        else:
            self.title_lbl.setStyleSheet("color: #0F172A;")
            self.sub_lbl.setStyleSheet("color: #64748B;")
            self.lbl_file_info.setStyleSheet("color: #475569;")
            self.setStyleSheet(
                """
                CtttTotalQuickViewDialog, QDialog { background-color: #F8FAFC; color: #0F172A; }
                QFrame#dialog_header_frame, QFrame#dialog_bottom_frame, QFrame#quick_kpi_card {
                    background-color: #FFFFFF;
                    border: 1px solid #CBD5E1;
                    border-radius: 6px;
                }
                QFrame#quick_kpi_card:hover { border: 1px solid #2563EB; }
                QGroupBox {
                    font-weight: bold;
                    border: 1px solid #CBD5E1;
                    border-radius: 6px;
                    margin-top: 6px;
                    padding-top: 10px;
                    color: #1E293B;
                    background-color: #FFFFFF;
                }
                QGroupBox::title { subcontrol-origin: margin; left: 8px; padding: 0 4px; color: #0284C7; }
                QLineEdit, QComboBox {
                    background-color: #FFFFFF; color: #0F172A;
                    border: 1px solid #CBD5E1; border-radius: 4px; padding: 4px 8px;
                }
                QTableWidget {
                    background-color: #FFFFFF; alternate-background-color: #F8FAFC;
                    color: #0F172A; border: 1px solid #CBD5E1; gridline-color: #E2E8F0; border-radius: 4px;
                }
                QTableWidget::item:selected { background-color: #DBEAFE; color: #1E40AF; }
                QHeaderView::section {
                    background-color: #F1F5F9; color: #475569; font-weight: bold;
                    border: 1px solid #CBD5E1; padding: 4px;
                }
                QPushButton {
                    background-color: #F1F5F9; color: #0F172A;
                    border: 1px solid #CBD5E1; border-radius: 4px; padding: 5px 10px;
                }
                QPushButton:hover { background-color: #E2E8F0; border-color: #94A3B8; }
                QPushButton#btn_discard_col_k {
                    background-color: #FFFBEB; color: #B45309;
                    border: 1px solid #F59E0B; border-radius: 4px; padding: 6px 12px;
                }
                QPushButton#btn_discard_col_k:hover { background-color: #FEF3C7; }
                QPushButton#btn_save_col_k {
                    background-color: #059669; color: #FFFFFF; font-weight: bold;
                    border: 1px solid #047857; border-radius: 4px; padding: 6px 14px;
                }
                QPushButton#btn_save_col_k:hover { background-color: #047857; }
                QPushButton#btn_save_col_k:disabled {
                    background-color: #E2E8F0; color: #94A3B8; border: 1px solid #CBD5E1;
                }
                QCheckBox { color: #0F172A; }
                """
            )
        self.btn_discard_col_k.setIcon(get_theme_manager().get_styled_icon("rotate-ccw"))
        self._update_col_k_save_controls(update_status=False)

    def retranslate_ui(self, _lang: str | None = None) -> None:
        self.setWindowTitle(t("cttt_quick_view.title"))
        self.title_lbl.setText(t("cttt_quick_view.header_title"))
        self.sub_lbl.setText(t("cttt_quick_view.header_subtitle"))
        self.lbl_ref_mode.setText(t("cttt_quick_view.lbl_ref_mode"))
        self.combo_ref_mode.setItemText(0, t("cttt_quick_view.ref_both"))
        self.combo_ref_mode.setItemText(1, t("cttt_quick_view.ref_r3"))
        self.combo_ref_mode.setItemText(2, t("cttt_quick_view.ref_plm"))
        self.lbl_machine.setText(t("cttt_quick_view.lbl_machine"))
        self.btn_browse_bom.setText(t("cttt_quick_view.btn_browse_bom"))
        self.btn_reload.setText(t("cttt_quick_view.btn_reload"))
        self.btn_export_excel.setText(t("cttt_quick_view.btn_export_excel"))
        self.btn_open_excel.setText(t("cttt_quick_view.btn_open_excel"))
        self.kpi_total.set_title(t("cttt_quick_view.kpi_total"))
        self.kpi_ok.set_title(t("cttt_quick_view.kpi_ok"))
        self.kpi_ng.set_title(t("cttt_quick_view.kpi_ng"))
        self.kpi_over.set_title(t("cttt_quick_view.kpi_over"))
        self.kpi_under.set_title(t("cttt_quick_view.kpi_under"))
        self.kpi_unexplained.set_title(t("cttt_quick_view.kpi_unexplained"))
        self.main_tabs.setTabText(0, t("cttt_quick_view.tab_parts"))
        self.main_tabs.setTabText(1, t("cttt_quick_view.tab_members"))
        self.txt_search.setPlaceholderText(t("cttt_quick_view.ph_search"))
        self.lbl_status_filter.setText(t("cttt_quick_view.lbl_status_filter"))
        self.lbl_member_filter.setText(t("cttt_quick_view.lbl_member_filter"))
        self.chk_unexplained_only.setText(t("cttt_quick_view.chk_unexplained_only"))
        self._populate_status_filter_options()
        self.parts_table.setHorizontalHeaderLabels([
            t("cttt_quick_view.col_part_code"),
            t("cttt_quick_view.col_part_name"),
            t("cttt_quick_view.col_sl_cttt"),
            t("cttt_quick_view.col_sl_r3"),
            t("cttt_quick_view.col_diff_r3"),
            t("cttt_quick_view.col_sl_plm"),
            t("cttt_quick_view.col_diff_plm"),
            t("cttt_quick_view.col_check"),
            t("cttt_quick_view.col_type"),
            t("cttt_quick_view.col_attr_members"),
            t("cttt_quick_view.col_all_members"),
            t("cttt_quick_view.col_explanation"),
        ])
        self.grp_drill_cttt.setTitle(t("cttt_quick_view.grp_drill_cttt"))
        self.grp_drill_ref.setTitle(t("cttt_quick_view.grp_drill_ref"))
        self.cttt_detail_table.setHorizontalHeaderLabels([
            t("cttt_quick_view.dcol_member"),
            t("cttt_quick_view.dcol_sub"),
            t("cttt_quick_view.dcol_page"),
            t("cttt_quick_view.dcol_qty"),
            t("cttt_quick_view.dcol_exp"),
        ])
        self.ref_detail_table.setHorizontalHeaderLabels([
            t("cttt_quick_view.rcol_source"),
            t("cttt_quick_view.rcol_unit"),
            t("cttt_quick_view.rcol_qty"),
            t("cttt_quick_view.rcol_owner"),
            t("cttt_quick_view.rcol_confidence"),
        ])
        self.member_table.setHorizontalHeaderLabels([
            t("cttt_quick_view.mcol_member"),
            t("cttt_quick_view.mcol_units"),
            t("cttt_quick_view.mcol_total_entered"),
            t("cttt_quick_view.mcol_over_count"),
            t("cttt_quick_view.mcol_over_qty"),
            t("cttt_quick_view.mcol_under_count"),
            t("cttt_quick_view.mcol_under_qty"),
            t("cttt_quick_view.mcol_missing_zero"),
            t("cttt_quick_view.mcol_suspected"),
            t("cttt_quick_view.mcol_unexplained"),
        ])
        self.btn_filter_in_tab1.setText(t("cttt_quick_view.btn_filter_in_tab1"))
        self.btn_copy_reminder.setText(t("cttt_quick_view.btn_copy_reminder"))
        self.member_parts_table.setHorizontalHeaderLabels([
            t("cttt_quick_view.mpcol_code"),
            t("cttt_quick_view.mpcol_name"),
            t("cttt_quick_view.mpcol_direction"),
            t("cttt_quick_view.mpcol_actual"),
            t("cttt_quick_view.mpcol_expected"),
            t("cttt_quick_view.mpcol_delta"),
            t("cttt_quick_view.mpcol_confidence"),
            t("cttt_quick_view.mpcol_location"),
            t("cttt_quick_view.mpcol_exp"),
        ])
        self.btn_discard_col_k.setText(t("cttt_quick_view.btn_discard_col_k"))
        self.btn_close.setText(t("common.close"))
        if not self.bom_path or not self.bom_path.is_file():
            self.lbl_file_info.setText(t("cttt_quick_view.lbl_no_file"))
        if self.report is not None:
            self._populate_member_filter_combo(self.report)
            self._render_parts_table()
            self._render_member_table()
        else:
            if self.combo_member_filter.count() > 0:
                self.combo_member_filter.setItemText(0, t("cttt_quick_view.filter_all_members"))
            self.lbl_shown_count.setText(t("cttt_quick_view.lbl_shown_count", shown=0, total=0))
            self.lbl_selected_member_hdr.setText(t("cttt_quick_view.lbl_selected_member_none"))
            self.lbl_status_bar.setText(t("cttt_quick_view.status_ready"))
        self._update_col_k_save_controls(update_status=True)

    def _populate_machine_combo(self) -> None:
        self.combo_machine.blockSignals(True)
        self.combo_machine.clear()
        has_map = len(self.machine_bom_map) > 0
        self.lbl_machine.setVisible(has_map)
        self.combo_machine.setVisible(has_map)
        for m_code, p in self.machine_bom_map.items():
            self.combo_machine.addItem(m_code, str(p))
        if self._initial_machine:
            idx = self.combo_machine.findText(self._initial_machine)
            if idx >= 0:
                self.combo_machine.setCurrentIndex(idx)
        self._prev_machine_index = self.combo_machine.currentIndex()
        self.combo_machine.blockSignals(False)

    def _on_machine_combo_changed(self, idx: int) -> None:
        if idx == self._prev_machine_index:
            return
        p_str = self.combo_machine.currentData()
        if not p_str:
            self._prev_machine_index = idx
            return
        p = Path(str(p_str))
        if self.bom_path is not None and p == self.bom_path:
            self._prev_machine_index = idx
            return
        if not self._confirm_discard_pending_edits():
            self.combo_machine.blockSignals(True)
            if self._prev_machine_index >= 0:
                self.combo_machine.setCurrentIndex(self._prev_machine_index)
            self.combo_machine.blockSignals(False)
            return
        self._pending_col_k_edits.clear()
        self._update_col_k_save_controls(update_status=False)
        self._prev_machine_index = idx
        if p.exists():
            self.load_workbook(p)

    def _on_ref_mode_changed(self, _idx: int) -> None:
        if self.bom_path and self.bom_path.exists():
            self.load_workbook(self.bom_path)

    def _on_browse_bom(self) -> None:
        if not self._confirm_discard_pending_edits():
            return
        start_dir = safe_dialog_start_dir(self.bom_path.parent if self.bom_path else "")
        chosen, _ = QFileDialog.getOpenFileName(
            self,
            t("cttt_quick_view.dlg_browse_title"),
            start_dir,
            t("common.file_filter_excel_xls"),
        )
        if chosen:
            self._pending_col_k_edits.clear()
            self._update_col_k_save_controls(update_status=False)
            self.load_workbook(Path(chosen), force_reload=True)

    def _on_reload_clicked(self) -> None:
        if self.bom_path and self.bom_path.exists():
            if not self._confirm_discard_pending_edits():
                return
            self._pending_col_k_edits.clear()
            self._update_col_k_save_controls(update_status=False)
            self.load_workbook(self.bom_path, force_reload=True)

    def load_workbook(self, bom_path: Path | str, force_reload: bool = False) -> None:
        """Load and analyze the specified BOM workbook (cached when unmodified)."""
        path = Path(bom_path)
        if not path.is_file():
            self.lbl_file_info.setText(t("cttt_quick_view.lbl_file_missing", name=path.name))
            return

        self.bom_path = path
        ref_mode = str(self.combo_ref_mode.currentData() or "both")
        stat = path.stat()
        mtime_str = datetime.datetime.fromtimestamp(stat.st_mtime).strftime("%d/%m/%Y %H:%M")
        self.lbl_file_info.setText(f"📁 {path.name}  ({mtime_str})")
        self.lbl_file_info.setToolTip(str(path))

        cache_key = (str(path.resolve()), stat.st_mtime, stat.st_size, ref_mode)
        self._load_generation = getattr(self, "_load_generation", 0) + 1
        load_gen = self._load_generation
        if not force_reload and cache_key in _REPORT_CACHE:
            _REPORT_CACHE.move_to_end(cache_key)
            self._on_report_loaded(_REPORT_CACHE[cache_key])
            return

        if "PYTEST_CURRENT_TEST" in os.environ:
            try:
                report = analyze_bom_cttt_total(path, reference_mode=ref_mode)
                _report_cache_put(cache_key, report)
                self._on_report_loaded(report)
            except Exception as exc:
                self._on_report_failed(sanitize_error_for_user(exc))
            return

        if self._worker is not None:
            from src.gui.async_scan import detach_running_qthread

            prev_wk = self._worker
            self._worker = None
            detach_running_qthread(prev_wk, wait_ms=100, signals=(prev_wk.finished_ok, prev_wk.failed))

        self._is_loading_report = True
        self.lbl_status_bar.setText(t("cttt_quick_view.status_loading", name=path.name))
        self.btn_reload.setEnabled(False)
        self.btn_browse_bom.setEnabled(False)
        self._update_col_k_save_controls(update_status=False)
        wk = CtttTotalLoadWorker(path, reference_mode=ref_mode, parent=self)
        self._worker = wk
        wk.finished_ok.connect(lambda rep, k=cache_key, g=load_gen: self._handle_worker_success(rep, k, g))
        wk.failed.connect(lambda err, g=load_gen: self._on_report_failed(err, g))
        wk.finished.connect(lambda w=wk: setattr(self, "_worker", None) if getattr(self, "_worker", None) is w else None)
        wk.finished.connect(wk.deleteLater)
        wk.start()

    def _handle_worker_success(
        self,
        report: CtttTotalAnalysisReport,
        cache_key: tuple[str, float, int, str],
        load_gen: int | None = None,
    ) -> None:
        _report_cache_put(cache_key, report)
        if load_gen is not None and load_gen != getattr(self, "_load_generation", load_gen):
            return
        self._is_loading_report = False
        self.btn_reload.setEnabled(True)
        self.btn_browse_bom.setEnabled(True)
        self._on_report_loaded(report)

    def _on_report_failed(self, err_msg: str, load_gen: int | None = None) -> None:
        if load_gen is not None and load_gen != getattr(self, "_load_generation", load_gen):
            return
        self._is_loading_report = False
        self.btn_reload.setEnabled(True)
        self.btn_browse_bom.setEnabled(True)
        self._update_col_k_save_controls(update_status=False)
        self.lbl_status_bar.setText(t("cttt_quick_view.status_error", error=err_msg))
        QMessageBox.critical(self, t("common.error"), t("cttt_quick_view.msg_load_error", error=err_msg))

    def _on_report_loaded(self, report: CtttTotalAnalysisReport) -> None:
        self.report = report
        kpi = report.kpi
        self.kpi_total.set_value(f"{kpi.get('total_cttt_parts', 0):,}")
        self.kpi_ok.set_value(f"{kpi.get('ok_count', 0):,}")
        self.kpi_ng.set_value(f"{kpi.get('ng_count', 0):,}")
        self.kpi_over.set_value(f"{kpi.get('over_count', 0):,}")
        self.kpi_under.set_value(f"{kpi.get('under_count', 0):,}")
        self.kpi_unexplained.set_value(f"{kpi.get('unexplained_ng_count', 0):,}")

        self._populate_member_filter_combo(report)
        self._apply_part_filters()
        self._render_member_table()
        self._update_loaded_status_bar()
        self._update_col_k_save_controls(update_status=bool(self._pending_col_k_edits))

    def _update_loaded_status_bar(self) -> None:
        if self.report is None:
            self.lbl_status_bar.setText(t("cttt_quick_view.status_ready"))
            return
        kpi = self.report.kpi
        self.lbl_status_bar.setText(
            t(
                "cttt_quick_view.status_loaded",
                total=kpi.get("total_cttt_parts", 0),
                ng=kpi.get("ng_count", 0),
                zero=kpi.get("missing_zero_count", 0),
                members=len(self.report.member_summaries),
            )
        )

    @staticmethod
    def _display_member_name(member: str) -> str:
        if member == UNASSIGNED_MEMBER_KEY:
            return t("cttt_quick_view.member_unassigned")
        if member == UNKNOWN_SHARED_MEMBER_KEY:
            return t("cttt_quick_view.unassigned_shared_unit")
        return member

    @staticmethod
    def _localize_member_display_text(text: str) -> str:
        if not text or text == "-":
            return text
        if UNASSIGNED_MEMBER_KEY in text:
            text = text.replace(UNASSIGNED_MEMBER_KEY, t("cttt_quick_view.member_unassigned"))
        if UNKNOWN_SHARED_MEMBER_KEY in text:
            text = text.replace(UNKNOWN_SHARED_MEMBER_KEY, t("cttt_quick_view.unassigned_shared_unit"))
        return text

    def _populate_member_filter_combo(self, report: CtttTotalAnalysisReport) -> None:
        prev_member = self._pending_member_filter or str(self.combo_member_filter.currentData() or "__ALL__")
        self._pending_member_filter = ""

        self.combo_member_filter.blockSignals(True)
        self.combo_member_filter.clear()
        self.combo_member_filter.addItem(t("cttt_quick_view.filter_all_members"), "__ALL__")
        for ms in report.member_summaries:
            issue_cnt = ms.over_count + ms.under_count + ms.missing_zero_count + ms.suspected_count
            disp_name = self._display_member_name(ms.member)
            label = f"{disp_name} ({issue_cnt})" if issue_cnt > 0 else disp_name
            self.combo_member_filter.addItem(label, ms.member)

        matched_idx = self.combo_member_filter.findData(prev_member)
        if matched_idx < 0 and prev_member and prev_member != "__ALL__":
            low = prev_member.lower()
            for i in range(self.combo_member_filter.count()):
                val = str(self.combo_member_filter.itemData(i) or "").lower()
                if val and (low == val or low in val):
                    matched_idx = i
                    break
        self.combo_member_filter.setCurrentIndex(matched_idx if matched_idx >= 0 else 0)
        self.combo_member_filter.blockSignals(False)

    def _on_kpi_card_clicked(self, filter_key: str) -> None:
        self.main_tabs.setCurrentIndex(0)
        if filter_key == "unexplained":
            idx = self.combo_status_filter.findData("ng_only")
            if idx >= 0:
                self.combo_status_filter.setCurrentIndex(idx)
            self.chk_unexplained_only.setChecked(True)
        else:
            self.chk_unexplained_only.setChecked(False)
            idx = self.combo_status_filter.findData(filter_key)
            if idx >= 0:
                self.combo_status_filter.setCurrentIndex(idx)

    def _row_matches_status_filter(self, r: CtttTotalPartRow, status_key: str) -> bool:
        if status_key == "ng_only":
            return r.in_cttt and r.overall_check == "NG"
        if status_key == "over":
            return r.in_cttt and r.discrepancy_type == "OVER"
        if status_key == "under":
            return r.in_cttt and r.discrepancy_type == "UNDER"
        if status_key == "missing_zero":
            return not r.in_cttt
        if status_key == "missing_r3":
            return r.in_cttt and r.kq_r3 == "#N/A"
        if status_key == "missing_plm":
            return r.in_cttt and r.kq_plm == "#N/A"
        if status_key == "ref_mismatch":
            return r.in_cttt and r.discrepancy_type == "REF_MISMATCH"
        if status_key == "ok_only":
            return r.in_cttt and r.overall_check == "OK"
        if status_key == "all_cttt":
            return r.in_cttt
        return True  # all_with_zero

    def _apply_part_filters(self) -> None:
        if self.report is None:
            self._filtered_rows = []
            self.parts_table.setRowCount(0)
            return

        status_key = str(self.combo_status_filter.currentData() or "ng_only")
        member_key = str(self.combo_member_filter.currentData() or "__ALL__")
        unexp_only = self.chk_unexplained_only.isChecked()
        q = self.txt_search.text().strip().lower()

        matched: list[CtttTotalPartRow] = []
        for r in self.report.rows:
            if not self._row_matches_status_filter(r, status_key):
                continue
            if unexp_only and (r.overall_check == "OK" or bool(r.combined_explanation)):
                continue
            if member_key != "__ALL__":
                in_entered = member_key in r.all_members
                in_attr = any(a.member == member_key and a.direction != "OK" for a in r.attributions)
                if not in_entered and not in_attr:
                    continue
            if q:
                haystack = " ".join([
                    r.part_code,
                    r.part_name,
                    r.attributed_members_display,
                    r.all_members_display,
                    r.combined_explanation,
                    *(e.sub_unit for e in r.cttt_entries),
                    *(o.unit_l2 for o in r.r3_occurrences),
                    *(o.unit_l2 for o in r.plm_occurrences),
                ]).lower()
                if q not in haystack:
                    continue
            matched.append(r)

        self._filtered_rows = matched
        self._render_parts_table()

    def _type_label(self, dtype: str) -> str:
        mapping = {
            "OK": t("cttt_quick_view.type_ok"),
            "OVER": t("cttt_quick_view.type_over"),
            "UNDER": t("cttt_quick_view.type_under"),
            "MISSING_ZERO": t("cttt_quick_view.type_missing_zero"),
            "MISSING_IN_R3": t("cttt_quick_view.type_missing_r3"),
            "MISSING_IN_PLM": t("cttt_quick_view.type_missing_plm"),
            "REF_MISMATCH": t("cttt_quick_view.type_ref_mismatch"),
        }
        return mapping.get(dtype, dtype)

    def _set_readonly_item(self, table: QTableWidget, row: int, col: int, item: QTableWidgetItem) -> None:
        item.setFlags(item.flags() & ~Qt.ItemFlag.ItemIsEditable)
        table.setItem(row, col, item)

    def _apply_col_k_item_style(
        self,
        item: QTableWidgetItem,
        row_obj: CtttTotalPartRow,
        is_dark: bool,
        is_pending: bool,
        from_fallback: bool,
    ) -> None:
        font = item.font()
        if is_pending:
            item.setBackground(QColor("#064E3B" if is_dark else "#D1FAE5"))
            item.setForeground(QColor("#6EE7B7" if is_dark else "#065F46"))
            font.setBold(True)
            font.setItalic(False)
            item.setFont(font)
            item.setToolTip(t("cttt_quick_view.tip_col_k_pending"))
        elif from_fallback:
            item.setData(Qt.ItemDataRole.BackgroundRole, None)
            item.setForeground(QColor("#94A3B8" if is_dark else "#64748B"))
            font.setBold(False)
            font.setItalic(True)
            item.setFont(font)
            item.setToolTip(t("cttt_quick_view.tip_col_k_from_cttt"))
        else:
            item.setData(Qt.ItemDataRole.BackgroundRole, None)
            item.setData(Qt.ItemDataRole.ForegroundRole, None)
            font.setBold(False)
            font.setItalic(False)
            item.setFont(font)
            if row_obj.explanation_cttt:
                item.setToolTip(t("cttt_quick_view.tip_col_k_with_cttt_note", cttt_note=row_obj.explanation_cttt))
            else:
                item.setToolTip(t("cttt_quick_view.tip_col_k_editable"))

    def _make_col_k_item(self, row_obj: CtttTotalPartRow, is_dark: bool) -> QTableWidgetItem:
        if row_obj.part_code in self._pending_col_k_edits:
            display_text = self._pending_col_k_edits[row_obj.part_code]
            is_pending = True
            from_fallback = False
        elif row_obj.explanation_col_k:
            display_text = row_obj.explanation_col_k
            is_pending = False
            from_fallback = False
        elif row_obj.explanation_cttt or row_obj.explanation_plm:
            display_text = row_obj.explanation_cttt or row_obj.explanation_plm
            is_pending = False
            from_fallback = True
        else:
            display_text = ""
            is_pending = False
            from_fallback = False

        item = QTableWidgetItem(display_text)
        item.setData(Qt.ItemDataRole.UserRole + 1, display_text)
        if row_obj.in_cttt:
            item.setFlags(item.flags() | Qt.ItemFlag.ItemIsEditable)
            self._apply_col_k_item_style(item, row_obj, is_dark, is_pending=is_pending, from_fallback=from_fallback)
        else:
            item.setFlags(item.flags() & ~Qt.ItemFlag.ItemIsEditable)
            item.setToolTip(t("cttt_quick_view.tip_col_k_readonly_zero"))
        return item

    def _on_part_item_changed(self, item: QTableWidgetItem) -> None:
        if self._rendering_parts_table or item.column() != 11:
            return
        self._handle_col_k_item_changed(self.parts_table, item, rendering_attr="_rendering_parts_table")

    def _on_member_part_item_changed(self, item: QTableWidgetItem) -> None:
        if self._rendering_member_parts_table or item.column() != 8:
            return
        self._handle_col_k_item_changed(
            self.member_parts_table, item, rendering_attr="_rendering_member_parts_table"
        )

    def _handle_col_k_item_changed(
        self,
        table: QTableWidget,
        item: QTableWidgetItem,
        rendering_attr: str,
    ) -> None:
        code_item = table.item(item.row(), 0)
        row_obj = code_item.data(Qt.ItemDataRole.UserRole) if code_item else None
        if not isinstance(row_obj, CtttTotalPartRow) or not row_obj.in_cttt:
            return

        new_val = item.text().strip()
        baseline = str(item.data(Qt.ItemDataRole.UserRole + 1) or "")
        if row_obj.part_code not in self._pending_col_k_edits and new_val == baseline:
            return

        orig_k = row_obj.explanation_col_k.strip()
        fallback = row_obj.explanation_cttt or row_obj.explanation_plm
        if new_val == orig_k:
            self._pending_col_k_edits.pop(row_obj.part_code, None)
            is_pending = False
            from_fallback = bool(not new_val and fallback)
            disp = fallback if from_fallback else new_val
        else:
            self._pending_col_k_edits[row_obj.part_code] = new_val
            is_pending = True
            from_fallback = False
            disp = new_val

        setattr(self, rendering_attr, True)
        try:
            if item.text() != disp:
                item.setText(disp)
            item.setData(Qt.ItemDataRole.UserRole + 1, disp)
            self._apply_col_k_item_style(
                item, row_obj, get_theme_manager().is_dark(), is_pending=is_pending, from_fallback=from_fallback
            )
        finally:
            setattr(self, rendering_attr, False)

        self._update_col_k_save_controls(update_status=True)

    def _on_main_tab_changed(self, tab_idx: int) -> None:
        if self.report is None:
            return
        is_dark = get_theme_manager().is_dark()
        if tab_idx == 0:
            self._rendering_parts_table = True
            try:
                for r_idx in range(self.parts_table.rowCount()):
                    c_item = self.parts_table.item(r_idx, 0)
                    row_obj = c_item.data(Qt.ItemDataRole.UserRole) if c_item else None
                    if isinstance(row_obj, CtttTotalPartRow):
                        self.parts_table.setItem(r_idx, 11, self._make_col_k_item(row_obj, is_dark))
            finally:
                self._rendering_parts_table = False
        elif tab_idx == 1:
            self._rendering_member_parts_table = True
            try:
                for r_idx in range(self.member_parts_table.rowCount()):
                    c_item = self.member_parts_table.item(r_idx, 0)
                    row_obj = c_item.data(Qt.ItemDataRole.UserRole) if c_item else None
                    if isinstance(row_obj, CtttTotalPartRow):
                        self.member_parts_table.setItem(r_idx, 8, self._make_col_k_item(row_obj, is_dark))
            finally:
                self._rendering_member_parts_table = False

    def _update_col_k_save_controls(self, update_status: bool = True) -> None:
        n = len(self._pending_col_k_edits)
        busy = self._is_loading_report or self._is_saving_col_k
        has_file = self.bom_path is not None and self.bom_path.is_file()
        can_save = n > 0 and has_file and not busy

        self.btn_save_col_k.setText(
            t("cttt_quick_view.btn_save_col_k_count", count=n) if n > 0 else t("cttt_quick_view.btn_save_col_k")
        )
        self.btn_save_col_k.setEnabled(can_save)
        self.btn_save_col_k.setIcon(
            get_theme_manager().get_styled_icon("save", color="#FFFFFF" if can_save else "#94A3B8")
        )
        self.btn_discard_col_k.setVisible(n > 0)
        self.btn_discard_col_k.setEnabled(n > 0 and not busy)

        if update_status and not busy:
            if n > 0:
                self.lbl_status_bar.setText(t("cttt_quick_view.status_pending_col_k", count=n))
            elif self.report is not None:
                self._update_loaded_status_bar()

    def _confirm_discard_pending_edits(self) -> bool:
        if not self._pending_col_k_edits:
            return True
        reply = QMessageBox.question(
            self,
            t("cttt_quick_view.msg_unsaved_col_k_title"),
            t("cttt_quick_view.msg_unsaved_col_k", count=len(self._pending_col_k_edits)),
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            QMessageBox.StandardButton.No,
        )
        return reply == QMessageBox.StandardButton.Yes

    def _on_discard_col_k_clicked(self) -> None:
        if not self._pending_col_k_edits:
            return
        self._pending_col_k_edits.clear()
        if self.report is not None:
            self._render_parts_table()
            self._on_member_row_selected()
        self._update_col_k_save_controls(update_status=True)

    def _set_busy_controls_during_save(self, busy: bool) -> None:
        self._is_saving_col_k = busy
        enabled = not busy
        self.btn_reload.setEnabled(enabled)
        self.btn_browse_bom.setEnabled(enabled)
        self.combo_machine.setEnabled(enabled)
        self.combo_ref_mode.setEnabled(enabled)
        self._update_col_k_save_controls(update_status=False)

    def _on_save_col_k_clicked(self) -> None:
        if not self._pending_col_k_edits or self.bom_path is None or self.report is None:
            return
        updates = dict(self._pending_col_k_edits)
        self._set_busy_controls_during_save(True)
        self.lbl_status_bar.setText(
            t("cttt_quick_view.status_saving_col_k", count=len(updates), name=self.bom_path.name)
        )

        if "PYTEST_CURRENT_TEST" in os.environ:
            try:
                res = save_cttt_total_explanations_to_bom(self.bom_path, updates)
                self._handle_save_col_k_done(res, updates)
            except Exception as exc:
                self._handle_save_col_k_failed(sanitize_error_for_user(exc))
            return

        from src.gui.async_scan import is_qthread_running

        if is_qthread_running(self._save_worker):
            self._save_worker.wait(2000)

        worker = CtttColKSaveWorker(self.bom_path, updates, parent=self)
        self._save_worker = worker
        worker.finished_ok.connect(
            lambda res, sub=updates: self._handle_save_col_k_done(res, sub)
        )
        worker.failed.connect(self._handle_save_col_k_failed)

        def _cleanup_save_worker(w: QThread = worker) -> None:
            if self._save_worker is w:
                self._save_worker = None
            try:
                w.deleteLater()
            except RuntimeError:
                pass

        worker.finished.connect(_cleanup_save_worker)
        worker.start()

    def _handle_save_col_k_failed(self, err_msg: str) -> None:
        self._set_busy_controls_during_save(False)
        self._update_col_k_save_controls(update_status=True)
        QMessageBox.warning(self, t("common.error"), t("cttt_quick_view.msg_save_col_k_err", error=err_msg))

    def _handle_save_col_k_done(
        self,
        result: CtttColKWriteResult,
        submitted_updates: dict[str, str],
    ) -> None:
        self._set_busy_controls_during_save(False)
        if result.error:
            self._update_col_k_save_controls(update_status=True)
            QMessageBox.warning(self, t("common.error"), t("cttt_quick_view.msg_save_col_k_err", error=result.error))
            return

        # Remember current selections across refresh
        sel_part_code = ""
        p_sel = self.parts_table.selectedItems()
        if p_sel:
            c_item = self.parts_table.item(p_sel[0].row(), 0)
            if c_item:
                sel_part_code = c_item.text()
        sel_ms = self._get_selected_member_summary()
        sel_member_name = sel_ms.member if sel_ms is not None else ""

        if self.report is not None:
            by_code = {r.part_code: r for r in self.report.rows}
            for code in result.updated_codes:
                if code in by_code:
                    by_code[code].explanation_col_k = submitted_updates.get(code, "")
                if code in submitted_updates and self._pending_col_k_edits.get(code) == submitted_updates[code]:
                    self._pending_col_k_edits.pop(code, None)

            recompute_report_explanation_stats(self.report)
            self.kpi_unexplained.set_value(f"{self.report.kpi.get('unexplained_ng_count', 0):,}")

            if self.bom_path and self.bom_path.is_file():
                resolved_str = str(self.bom_path.resolve())
                for k in [k for k in _REPORT_CACHE if k[0] == resolved_str]:
                    _REPORT_CACHE.pop(k, None)
                stat = self.bom_path.stat()
                self.report.mtime = stat.st_mtime
                self.report.file_size = stat.st_size
                mtime_str = datetime.datetime.fromtimestamp(stat.st_mtime).strftime("%d/%m/%Y %H:%M")
                self.lbl_file_info.setText(f"📁 {self.bom_path.name}  ({mtime_str})")
                _report_cache_put((resolved_str, stat.st_mtime, stat.st_size, self.report.reference_mode), self.report)

            self._apply_part_filters()
            self._render_member_table()

            if sel_part_code:
                for r_i in range(self.parts_table.rowCount()):
                    it = self.parts_table.item(r_i, 0)
                    if it and it.text() == sel_part_code:
                        self.parts_table.selectRow(r_i)
                        break
            if sel_member_name:
                for r_i in range(self.member_table.rowCount()):
                    it = self.member_table.item(r_i, 0)
                    ms_row = it.data(Qt.ItemDataRole.UserRole) if it else None
                    if isinstance(ms_row, MemberDiscrepancySummary) and ms_row.member == sel_member_name:
                        self.member_table.selectRow(r_i)
                        break

        self._update_col_k_save_controls(update_status=False)
        bom_name = self.bom_path.name if self.bom_path else "BOM"
        engine = "Excel COM" if result.used_excel_com else "OpenPyXL"
        self.lbl_status_bar.setText(
            t("cttt_quick_view.status_saved_col_k", updated=result.updated_count, name=bom_name)
        )
        self.col_k_saved.emit(result)

        if result.skipped_codes:
            preview = ", ".join(result.skipped_codes[:10])
            if len(result.skipped_codes) > 10:
                preview += f", ... (+{len(result.skipped_codes) - 10})"
            QMessageBox.warning(
                self,
                t("common.success"),
                t(
                    "cttt_quick_view.msg_save_col_k_partial",
                    updated=result.updated_count,
                    name=bom_name,
                    engine=engine,
                    skipped=len(result.skipped_codes),
                    codes=preview,
                ),
            )
        else:
            QMessageBox.information(
                self,
                t("common.success"),
                t(
                    "cttt_quick_view.msg_save_col_k_ok",
                    updated=result.updated_count,
                    name=bom_name,
                    engine=engine,
                ),
            )

    def _render_parts_table(self) -> None:
        if self.report is None:
            return
        total_cttt = self.report.kpi.get("total_cttt_parts", len(self.report.rows))
        self.lbl_shown_count.setText(
            t("cttt_quick_view.lbl_shown_count", shown=len(self._filtered_rows), total=total_cttt)
        )

        is_dark = get_theme_manager().is_dark()
        ok_bg = QColor("#064E3B" if is_dark else "#DCFCE7")
        ok_fg = QColor("#6EE7B7" if is_dark else "#166534")
        ng_bg = QColor("#450A0A" if is_dark else "#FEE2E2")
        ng_fg = QColor("#FCA5A5" if is_dark else "#991B1B")
        warn_bg = QColor("#451A03" if is_dark else "#FEF3C7")
        warn_fg = QColor("#FCD34D" if is_dark else "#92400E")

        self._rendering_parts_table = True
        try:
            self.parts_table.setSortingEnabled(False)
            self.parts_table.setRowCount(len(self._filtered_rows))

            for r_idx, row_obj in enumerate(self._filtered_rows):
                code_item = QTableWidgetItem(row_obj.part_code)
                code_item.setData(Qt.ItemDataRole.UserRole, row_obj)
                self._set_readonly_item(self.parts_table, r_idx, 0, code_item)
                self._set_readonly_item(self.parts_table, r_idx, 1, QTableWidgetItem(row_obj.part_name))

                c_cttt = _NumericTableItem(_fmt_num(row_obj.cttt_qty), row_obj.cttt_qty)
                c_cttt.setTextAlignment(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
                self._set_readonly_item(self.parts_table, r_idx, 2, c_cttt)

                c_r3 = _NumericTableItem(_fmt_num(row_obj.r3_qty), row_obj.r3_qty)
                c_r3.setTextAlignment(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
                if row_obj.kq_r3 == "#N/A":
                    c_r3.setBackground(ng_bg)
                    c_r3.setForeground(ng_fg)
                self._set_readonly_item(self.parts_table, r_idx, 3, c_r3)

                c_dr3 = _NumericTableItem(_fmt_signed(row_obj.diff_r3), row_obj.diff_r3)
                c_dr3.setTextAlignment(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
                if row_obj.diff_r3 is not None and abs(row_obj.diff_r3) >= 1e-6:
                    c_dr3.setForeground(QColor("#FBBF24" if is_dark else "#B45309"))
                self._set_readonly_item(self.parts_table, r_idx, 4, c_dr3)

                c_plm = _NumericTableItem(_fmt_num(row_obj.plm_qty), row_obj.plm_qty)
                c_plm.setTextAlignment(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
                if row_obj.kq_plm == "#N/A":
                    c_plm.setBackground(ng_bg)
                    c_plm.setForeground(ng_fg)
                self._set_readonly_item(self.parts_table, r_idx, 5, c_plm)

                c_dplm = _NumericTableItem(_fmt_signed(row_obj.diff_plm), row_obj.diff_plm)
                c_dplm.setTextAlignment(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
                if row_obj.diff_plm is not None and abs(row_obj.diff_plm) >= 1e-6:
                    c_dplm.setForeground(QColor("#FBBF24" if is_dark else "#B45309"))
                self._set_readonly_item(self.parts_table, r_idx, 6, c_dplm)

                chk_item = QTableWidgetItem(row_obj.overall_check)
                chk_item.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
                chk_item.setBackground(ok_bg if row_obj.overall_check == "OK" else ng_bg)
                chk_item.setForeground(ok_fg if row_obj.overall_check == "OK" else ng_fg)
                self._set_readonly_item(self.parts_table, r_idx, 7, chk_item)

                type_item = QTableWidgetItem(self._type_label(row_obj.discrepancy_type))
                type_item.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
                if row_obj.discrepancy_type in ("OVER", "UNDER", "MISSING_ZERO"):
                    type_item.setBackground(warn_bg)
                    type_item.setForeground(warn_fg)
                elif row_obj.discrepancy_type != "OK":
                    type_item.setBackground(ng_bg)
                    type_item.setForeground(ng_fg)
                self._set_readonly_item(self.parts_table, r_idx, 8, type_item)

                attr_txt = self._localize_member_display_text(row_obj.attributed_members_display)
                attr_item = QTableWidgetItem(attr_txt)
                if attr_txt != "-":
                    attr_item.setForeground(QColor("#F87171" if is_dark else "#B91C1C"))
                self._set_readonly_item(self.parts_table, r_idx, 9, attr_item)

                all_mem_txt = self._localize_member_display_text(row_obj.all_members_display)
                self._set_readonly_item(self.parts_table, r_idx, 10, QTableWidgetItem(all_mem_txt))
                self.parts_table.setItem(r_idx, 11, self._make_col_k_item(row_obj, is_dark))

            self.parts_table.horizontalHeader().setSortIndicator(-1, Qt.SortOrder.AscendingOrder)
            self.parts_table.setSortingEnabled(True)
            auto_fit_table_columns(self.parts_table)

            if self.parts_table.rowCount() > 0:
                self.parts_table.selectRow(0)
            else:
                self.cttt_detail_table.setRowCount(0)
                self.ref_detail_table.setRowCount(0)
        finally:
            self._rendering_parts_table = False

    def _on_part_row_selected(self) -> None:
        sel = self.parts_table.selectedItems()
        if not sel:
            self.cttt_detail_table.setRowCount(0)
            self.ref_detail_table.setRowCount(0)
            return

        row_idx = sel[0].row()
        code_item = self.parts_table.item(row_idx, 0)
        row_obj = code_item.data(Qt.ItemDataRole.UserRole) if code_item else None
        if not isinstance(row_obj, CtttTotalPartRow):
            return

        self.grp_drill_cttt.setTitle(
            t("cttt_quick_view.grp_drill_cttt_part", code=row_obj.part_code, count=len(row_obj.cttt_entries))
        )
        self.cttt_detail_table.setRowCount(len(row_obj.cttt_entries))
        for idx, ent in enumerate(row_obj.cttt_entries):
            self.cttt_detail_table.setItem(idx, 0, QTableWidgetItem(self._display_member_name(ent.member)))
            self.cttt_detail_table.setItem(idx, 1, QTableWidgetItem(ent.sub_unit))
            page_item = QTableWidgetItem(ent.page)
            page_item.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
            self.cttt_detail_table.setItem(idx, 2, page_item)
            q_item = QTableWidgetItem(_fmt_num(ent.qty))
            q_item.setTextAlignment(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
            self.cttt_detail_table.setItem(idx, 3, q_item)
            self.cttt_detail_table.setItem(idx, 4, QTableWidgetItem(ent.explanation))

        all_occs = row_obj.r3_occurrences + row_obj.plm_occurrences
        self.grp_drill_ref.setTitle(
            t(
                "cttt_quick_view.grp_drill_ref_part",
                code=row_obj.part_code,
                r3=len(row_obj.r3_occurrences),
                plm=len(row_obj.plm_occurrences),
            )
        )
        self.ref_detail_table.setRowCount(len(all_occs))
        for idx, occ in enumerate(all_occs):
            src_item = QTableWidgetItem(occ.source)
            src_item.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
            self.ref_detail_table.setItem(idx, 0, src_item)
            unit_txt = occ.unit_l3 or occ.unit_l2 or occ.parent_name or "-"
            if occ.unit_l2 and occ.unit_l3 and occ.unit_l3 != occ.unit_l2:
                unit_txt = f"{occ.unit_l2} › {occ.unit_l3}"
            self.ref_detail_table.setItem(idx, 1, QTableWidgetItem(unit_txt))
            q_item = QTableWidgetItem(_fmt_num(occ.qty))
            q_item.setTextAlignment(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
            self.ref_detail_table.setItem(idx, 2, q_item)
            owner_txt = occ.inferred_owner or t("cttt_quick_view.unassigned_shared_unit")
            self.ref_detail_table.setItem(idx, 3, QTableWidgetItem(owner_txt))
            conf_txt = f"{occ.owner_purity * 100:.0f}%" if occ.inferred_owner else "-"
            conf_item = QTableWidgetItem(conf_txt)
            conf_item.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
            self.ref_detail_table.setItem(idx, 4, conf_item)

    def _render_member_table(self) -> None:
        if self.report is None:
            self.member_table.setRowCount(0)
            self.member_parts_table.setRowCount(0)
            return

        summaries = self.report.member_summaries
        is_dark = get_theme_manager().is_dark()
        self.member_table.setSortingEnabled(False)
        self.member_table.setRowCount(len(summaries))

        for r_idx, ms in enumerate(summaries):
            m_item = QTableWidgetItem(self._display_member_name(ms.member))
            m_item.setData(Qt.ItemDataRole.UserRole, ms)
            self.member_table.setItem(r_idx, 0, m_item)

            units_txt = ", ".join(ms.owned_units[:3])
            if len(ms.owned_units) > 3:
                units_txt += f" (+{len(ms.owned_units) - 3})"
            self.member_table.setItem(r_idx, 1, QTableWidgetItem(units_txt or "-"))

            nums = [
                (2, ms.total_parts_entered, None),
                (3, ms.over_count, QColor("#FBBF24" if is_dark else "#B45309") if ms.over_count > 0 else None),
                (4, ms.over_total_qty, None),
                (5, ms.under_count, QColor("#F87171" if is_dark else "#B91C1C") if ms.under_count > 0 else None),
                (6, ms.under_total_qty, None),
                (7, ms.missing_zero_count, QColor("#38BDF8" if is_dark else "#0369A1") if ms.missing_zero_count > 0 else None),
                (8, ms.suspected_count, None),
                (9, ms.unexplained_ng_count, QColor("#F87171" if is_dark else "#DC2626") if ms.unexplained_ng_count > 0 else None),
            ]
            for col_i, val, fg in nums:
                item = _NumericTableItem(_fmt_num(float(val)), float(val))
                item.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
                if fg is not None:
                    item.setForeground(fg)
                self.member_table.setItem(r_idx, col_i, item)

        self.member_table.horizontalHeader().setSortIndicator(-1, Qt.SortOrder.AscendingOrder)
        self.member_table.setSortingEnabled(True)
        auto_fit_table_columns(self.member_table)
        if self.member_table.rowCount() > 0:
            self.member_table.selectRow(0)

    def _get_selected_member_summary(self) -> MemberDiscrepancySummary | None:
        sel = self.member_table.selectedItems()
        if not sel:
            return None
        row_idx = sel[0].row()
        item = self.member_table.item(row_idx, 0)
        ms = item.data(Qt.ItemDataRole.UserRole) if item else None
        return ms if isinstance(ms, MemberDiscrepancySummary) else None

    def _collect_member_issue_rows(self, member_name: str) -> list[tuple[CtttTotalPartRow, Any]]:
        if self.report is None:
            return []
        items: list[tuple[CtttTotalPartRow, Any]] = []
        for row_obj in self.report.rows:
            for attr in row_obj.attributions:
                if attr.member == member_name and attr.direction != "OK":
                    items.append((row_obj, attr))
        return items

    def _on_member_row_selected(self) -> None:
        ms = self._get_selected_member_summary()
        if ms is None:
            self.lbl_selected_member_hdr.setText(t("cttt_quick_view.lbl_selected_member_none"))
            self.member_parts_table.setRowCount(0)
            return

        issue_rows = self._collect_member_issue_rows(ms.member)
        self.lbl_selected_member_hdr.setText(
            t(
                "cttt_quick_view.lbl_selected_member",
                member=self._display_member_name(ms.member),
                count=len(issue_rows),
            )
        )

        is_dark = get_theme_manager().is_dark()
        self._rendering_member_parts_table = True
        try:
            self.member_parts_table.setRowCount(len(issue_rows))
            for idx, (row_obj, attr) in enumerate(issue_rows):
                code_item = QTableWidgetItem(row_obj.part_code)
                code_item.setData(Qt.ItemDataRole.UserRole, row_obj)
                self._set_readonly_item(self.member_parts_table, idx, 0, code_item)
                self._set_readonly_item(self.member_parts_table, idx, 1, QTableWidgetItem(row_obj.part_name))

                if not row_obj.in_cttt:
                    dir_txt = t("cttt_quick_view.dir_missing_zero")
                elif row_obj.discrepancy_type == "REF_MISMATCH":
                    dir_txt = t("cttt_quick_view.dir_ref_mismatch", src=attr.reference_source)
                elif attr.direction == "OVER":
                    dir_txt = t("cttt_quick_view.dir_over")
                elif attr.direction == "UNDER":
                    dir_txt = t("cttt_quick_view.dir_under")
                else:
                    dir_txt = t("cttt_quick_view.dir_suspected")
                dir_item = QTableWidgetItem(dir_txt)
                dir_item.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
                if attr.direction == "OVER":
                    dir_item.setForeground(QColor("#FBBF24" if is_dark else "#B45309"))
                elif attr.direction == "UNDER":
                    dir_item.setForeground(QColor("#F87171" if is_dark else "#B91C1C"))
                self._set_readonly_item(self.member_parts_table, idx, 2, dir_item)

                a_item = QTableWidgetItem(_fmt_num(attr.actual_qty))
                a_item.setTextAlignment(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
                self._set_readonly_item(self.member_parts_table, idx, 3, a_item)

                e_item = QTableWidgetItem(_fmt_num(attr.expected_qty) if attr.expected_qty is not None else "?")
                e_item.setTextAlignment(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
                self._set_readonly_item(self.member_parts_table, idx, 4, e_item)

                d_item = QTableWidgetItem(_fmt_signed(attr.delta) if attr.delta is not None else "?")
                d_item.setTextAlignment(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
                self._set_readonly_item(self.member_parts_table, idx, 5, d_item)

                conf_map = {
                    "EXACT": t("cttt_quick_view.conf_exact"),
                    "UNIT_INFERRED": t("cttt_quick_view.conf_unit"),
                    "SUSPECTED": t("cttt_quick_view.conf_suspected"),
                }
                c_item = QTableWidgetItem(conf_map.get(attr.confidence, attr.confidence))
                c_item.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
                self._set_readonly_item(self.member_parts_table, idx, 6, c_item)

                locs = list(attr.units)
                for ent in row_obj.cttt_entries:
                    if ent.member == ms.member:
                        loc = f"{ent.sub_unit} (Tr.{ent.page})" if ent.page else ent.sub_unit
                        if loc and loc not in locs:
                            locs.append(loc)
                self._set_readonly_item(self.member_parts_table, idx, 7, QTableWidgetItem("; ".join(locs[:3])))
                self.member_parts_table.setItem(idx, 8, self._make_col_k_item(row_obj, is_dark))
        finally:
            self._rendering_member_parts_table = False

    def _on_filter_member_in_tab1(self) -> None:
        ms = self._get_selected_member_summary()
        if ms is None:
            return
        idx = self.combo_member_filter.findData(ms.member)
        if idx >= 0:
            self.combo_member_filter.setCurrentIndex(idx)
        st_idx = self.combo_status_filter.findData("all_with_zero" if ms.missing_zero_count > 0 else "ng_only")
        if st_idx >= 0:
            self.combo_status_filter.setCurrentIndex(st_idx)
        self.main_tabs.setCurrentIndex(0)

    def _on_copy_member_reminder(self) -> None:
        ms = self._get_selected_member_summary()
        if ms is None or self.report is None:
            return
        issue_rows = self._collect_member_issue_rows(ms.member)
        disp_member = self._display_member_name(ms.member)
        bom_name = self.bom_path.name if self.bom_path else "BOM"
        lines = [t("cttt_quick_view.reminder_header", member=disp_member, bom=bom_name)]
        if not issue_rows:
            lines.append(t("cttt_quick_view.reminder_none"))
        else:
            for idx, (row_obj, attr) in enumerate(issue_rows[:50], start=1):
                if not row_obj.in_cttt:
                    tag = t(
                        "cttt_quick_view.rem_tag_missing_zero",
                        src=attr.reference_source,
                        expected=_fmt_num(attr.expected_qty),
                    )
                elif attr.delta is not None:
                    key = "cttt_quick_view.rem_tag_over" if attr.delta > 0 else "cttt_quick_view.rem_tag_under"
                    tag = t(
                        key,
                        delta=_fmt_signed(attr.delta),
                        actual=_fmt_num(attr.actual_qty),
                        src=attr.reference_source,
                        expected=_fmt_num(attr.expected_qty),
                    )
                else:
                    tag = t(
                        "cttt_quick_view.rem_tag_ref_mismatch",
                        actual=_fmt_num(attr.actual_qty),
                        r3=_fmt_num(row_obj.r3_qty),
                        plm=_fmt_num(row_obj.plm_qty),
                    )
                unit_hint = f" [{', '.join(attr.units[:2])}]" if attr.units else ""
                lines.append(f"{idx}. {row_obj.part_code} - {row_obj.part_name}: {tag}{unit_hint}")
            if len(issue_rows) > 50:
                lines.append(f"... (+{len(issue_rows) - 50})")

        QApplication.clipboard().setText("\n".join(lines))
        self.lbl_status_bar.setText(t("cttt_quick_view.status_copied_reminder", member=disp_member, count=len(issue_rows)))

    def _on_export_excel(self) -> None:
        if self.report is None:
            return
        stem = self.bom_path.stem if self.bom_path else "CTTT_Total"
        default_name = f"{stem}_TongHopSaiKhac.xlsx"
        default_dir = safe_dialog_start_dir(
            self.bom_path.parent / default_name if self.bom_path else default_name,
            allow_filename=True,
        )
        out_path, _ = QFileDialog.getSaveFileName(
            self,
            t("cttt_quick_view.dlg_export_title"),
            default_dir,
            t("common.file_filter_xlsx"),
        )
        if not out_path:
            return
        try:
            saved = export_cttt_total_analysis_to_excel(
                self.report,
                out_path,
                rows_to_export=self._filtered_rows if self._filtered_rows is not None else None,
            )
            QMessageBox.information(
                self,
                t("common.success"),
                t("cttt_quick_view.msg_export_ok", path=saved),
            )
        except Exception as exc:
            QMessageBox.critical(
                self,
                t("common.error"),
                t("cttt_quick_view.msg_export_err", error=sanitize_error_for_user(exc)),
            )

    def _on_open_in_excel(self) -> None:
        if not self.bom_path or not self.bom_path.exists():
            return
        try:
            os.startfile(str(self.bom_path))
        except Exception:
            subprocess.Popen(["explorer", str(self.bom_path)], shell=False)
