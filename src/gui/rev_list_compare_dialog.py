"""Interactive Dialog for Design Rev List Import, R3 vs Design Rev Comparison & Sheet Injection.

Provides:
1. Read-only comparison between Engineering Design Rev List (`本生産 Rev` / `先行組立 Rev`)
   and SAP R3 `RevLev` inside `BOM_*.xlsm` without locking LAN workbooks.
2. Automatic body + packing sheet selection and machine variant column matching (`T10...` <-> `110...`).
3. Interactive KPI cards, instant search, status/unit filters, and standalone Excel export.
4. One-click `Rev_List` sheet injection (single BOM or batch across multiple BOMs) with
   dynamic `INDEX/MATCH` Excel formulas referencing sheet `R3`.
"""

from __future__ import annotations

import logging
import os
from pathlib import Path
import subprocess
from typing import Any

from PyQt6.QtCore import Qt, QThread, pyqtSignal
from PyQt6.QtGui import QColor, QFont
from PyQt6.QtWidgets import (
    QAbstractItemView,
    QCheckBox,
    QComboBox,
    QDialog,
    QFileDialog,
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

from src.core.rev_list_comparator import (
    RevCompareReport,
    RevCompareRow,
    RevSheetInjectResult,
    compare_r3_vs_rev_list,
    export_rev_compare_to_excel,
    inject_rev_list_batch,
    inject_rev_list_sheet_into_bom,
    parse_rev_list_workbook,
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

_LAST_REV_LIST_PATH: Path | None = None


from src.gui.styles.widgets import NumericTableItem as _NumericTableItem


class _KpiCard(QFrame):
    """Clickable KPI summary card that activates its linked filter in the table."""

    clicked = pyqtSignal(str)

    def __init__(self, filter_key: str, accent_hex: str, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.filter_key = filter_key
        self.accent_hex = accent_hex
        self.setCursor(Qt.CursorShape.PointingHandCursor)
        self.setObjectName("rev_kpi_card")

        vbox = QVBoxLayout(self)
        vbox.setContentsMargins(10, 6, 10, 6)
        vbox.setSpacing(2)

        self.lbl_value = QLabel("0")
        self.lbl_value.setFont(QFont("Calibri", 15, QFont.Weight.Bold))
        self.lbl_title = QLabel("")
        self.lbl_title.setFont(QFont("Calibri", 9))

        vbox.addWidget(self.lbl_value)
        vbox.addWidget(self.lbl_title)

    def mousePressEvent(self, event: Any) -> None:
        if event.button() == Qt.MouseButton.LeftButton:
            self.clicked.emit(self.filter_key)
        super().mousePressEvent(event)

    def update_content(self, title: str, value: int, is_dark: bool, active: bool = False) -> None:
        self.lbl_title.setText(title)
        self.lbl_value.setText(f"{value:,}")
        if is_dark:
            bg = "#1E293B" if active else "#151D2A"
            border = self.accent_hex if active else "#2A374A"
            title_col = "#CBD5E1"
        else:
            bg = "#E0F2FE" if active else "#FFFFFF"
            border = self.accent_hex if active else "#CBD5E1"
            title_col = "#475569"
        self.setStyleSheet(
            f"QFrame#rev_kpi_card {{ background-color: {bg}; border: 1.5px solid {border}; "
            f"border-left: 4px solid {self.accent_hex}; border-radius: 6px; }}"
        )
        self.lbl_value.setStyleSheet(f"color: {self.accent_hex}; background: transparent;")
        self.lbl_title.setStyleSheet(f"color: {title_col}; background: transparent;")


class RevCompareLoadWorker(QThread):
    """Background worker parsing Rev List + R3 and running comparison off the UI thread."""

    finished_ok = pyqtSignal(object)
    failed = pyqtSignal(str)

    def __init__(
        self,
        bom_path: Path,
        rev_list_path: Path,
        rev_mode: str,
        filter_by_machine: bool,
        parsed_rev_list: Any | None = None,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self.bom_path = bom_path
        self.rev_list_path = rev_list_path
        self.rev_mode = rev_mode
        self.filter_by_machine = filter_by_machine
        self.parsed_rev_list = parsed_rev_list

    def run(self) -> None:
        try:
            parsed = self.parsed_rev_list or parse_rev_list_workbook(self.rev_list_path)
            report = compare_r3_vs_rev_list(
                bom_path=self.bom_path,
                rev_list_path=self.rev_list_path,
                rev_mode=self.rev_mode,
                filter_by_machine=self.filter_by_machine,
                parsed_rev_list=parsed,
            )
            self.finished_ok.emit((parsed, report))
        except Exception as ex:
            logger.exception("Error comparing Design Rev List vs R3: %s", ex)
            self.failed.emit(sanitize_error_for_user(ex))


class RevSheetInjectWorker(QThread):
    """Background worker injecting `Rev_List` sheet into one or more BOM workbooks."""

    progress = pyqtSignal(int, int, str)
    finished_ok = pyqtSignal(object)  # list[RevSheetInjectResult]
    failed = pyqtSignal(str)

    def __init__(
        self,
        bom_paths: list[Path],
        rev_list_path: Path,
        rev_mode: str,
        filter_by_machine: bool,
        parsed_rev_list: Any | None = None,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self.bom_paths = bom_paths
        self.rev_list_path = rev_list_path
        self.rev_mode = rev_mode
        self.filter_by_machine = filter_by_machine
        self.parsed_rev_list = parsed_rev_list

    def run(self) -> None:
        try:
            if len(self.bom_paths) == 1:
                self.progress.emit(1, 1, self.bom_paths[0].name)
                res = inject_rev_list_sheet_into_bom(
                    bom_path=self.bom_paths[0],
                    rev_list_path=self.rev_list_path,
                    rev_mode=self.rev_mode,
                    filter_by_machine=self.filter_by_machine,
                    parsed_rev_list=self.parsed_rev_list,
                )
                self.finished_ok.emit([res])
            else:
                results = inject_rev_list_batch(
                    bom_paths=self.bom_paths,
                    rev_list_path=self.rev_list_path,
                    rev_mode=self.rev_mode,
                    filter_by_machine=self.filter_by_machine,
                    progress_callback=lambda idx, tot, name: self.progress.emit(idx, tot, name),
                )
                self.finished_ok.emit(results)
        except Exception as ex:
            logger.exception("Error injecting Rev_List sheet: %s", ex)
            self.failed.emit(sanitize_error_for_user(ex))


def _fmt_qty(val: float | None) -> str:
    if val is None:
        return "-"
    if abs(val - round(val)) < 1e-6:
        return str(int(round(val)))
    return f"{val:.2f}".rstrip("0").rstrip(".")


class RevListCompareDialog(QDialog):
    """Dialog to compare DMT/PMT Design Rev List vs SAP R3 RevLev and inject sheet `Rev_List`."""

    sheet_injected = pyqtSignal(str, int)  # (bom_path_str, rows_written)

    def __init__(
        self,
        bom_path: Path | str | None = None,
        rev_list_path: Path | str | None = None,
        machine_bom_map: dict[str, Path] | None = None,
        initial_machine: str | None = None,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self.setWindowTitle(t("rev_compare.title"))
        self.setAttribute(Qt.WidgetAttribute.WA_StyledBackground, True)
        self.setAutoFillBackground(True)

        global _LAST_REV_LIST_PATH
        self.bom_path: Path | None = Path(bom_path) if bom_path else None
        self.rev_list_path: Path | None = (
            Path(rev_list_path)
            if rev_list_path
            else (_LAST_REV_LIST_PATH if (_LAST_REV_LIST_PATH and _LAST_REV_LIST_PATH.exists()) else None)
        )
        self.machine_bom_map: dict[str, Path] = dict(machine_bom_map or {})
        self._initial_machine = initial_machine
        self._parsed_rev_cache: Any | None = None
        self._parsed_cache_key: tuple[str, float] | None = None
        self.report: RevCompareReport | None = None
        self._filtered_rows: list[RevCompareRow] = []
        self._load_worker: RevCompareLoadWorker | None = None
        self._inject_worker: RevSheetInjectWorker | None = None
        self._active_kpi_key: str = "all_rev_list"

        self._init_ui()
        self._apply_theme()
        apply_smart_dialog_geometry(
            self,
            ideal_w=1260,
            ideal_h=760,
            min_w=900,
            min_h=520,
            max_w_ratio=0.95,
            max_h_ratio=0.90,
            margin_bottom=20,
        )
        get_i18n().subscribe(self.retranslate_ui)
        get_theme_manager().theme_changed.connect(self._on_theme_changed)

        self._populate_machine_combo()
        if self.bom_path and self.bom_path.exists() and self.rev_list_path and self.rev_list_path.exists():
            self.run_compare()
        else:
            self._update_file_labels()
            self._update_action_buttons()

    def showEvent(self, event: Any) -> None:
        super().showEvent(event)
        ensure_window_fits_screen(self, margin_bottom=20)

    def _cleanup_resources(self) -> None:
        from src.gui.async_scan import detach_running_qthread

        for attr, sig_names in (
            ("_load_worker", ("finished_ok", "failed")),
            ("_inject_worker", ("progress", "finished_ok", "failed")),
        ):
            wk = getattr(self, attr, None)
            if wk is not None:
                setattr(self, attr, None)
                sigs = [getattr(wk, s) for s in sig_names if hasattr(wk, s)]
                detach_running_qthread(wk, wait_ms=1000, signals=sigs)
        try:
            get_theme_manager().theme_changed.disconnect(self._on_theme_changed)
        except Exception:
            pass
        try:
            get_i18n().unsubscribe(self.retranslate_ui)
        except Exception:
            pass

    def closeEvent(self, event: Any) -> None:
        self._cleanup_resources()
        super().closeEvent(event)

    def done(self, result: int) -> None:
        self._cleanup_resources()
        super().done(result)

    def _init_ui(self) -> None:
        root = QVBoxLayout(self)
        root.setContentsMargins(10, 10, 10, 10)
        root.setSpacing(8)

        # 1. Header Card
        self.header_frame = QFrame()
        self.header_frame.setObjectName("rev_header_frame")
        h_vbox = QVBoxLayout(self.header_frame)
        h_vbox.setContentsMargins(12, 8, 12, 8)
        h_vbox.setSpacing(6)

        row_top = QHBoxLayout()
        icon_lbl = QLabel()
        icon_lbl.setPixmap(get_theme_manager().get_styled_icon("check-circle").pixmap(26, 26))
        row_top.addWidget(icon_lbl)

        t_vbox = QVBoxLayout()
        t_vbox.setSpacing(1)
        self.title_lbl = QLabel(t("rev_compare.header_title"))
        self.title_lbl.setFont(QFont("Calibri", 12, QFont.Weight.Bold))
        self.sub_lbl = QLabel(t("rev_compare.header_subtitle"))
        self.sub_lbl.setFont(QFont("Calibri", 9))
        t_vbox.addWidget(self.title_lbl)
        t_vbox.addWidget(self.sub_lbl)
        row_top.addLayout(t_vbox, 1)

        self.lbl_machine = QLabel(t("rev_compare.lbl_machine"))
        self.lbl_machine.setFont(QFont("Calibri", 9, QFont.Weight.Bold))
        row_top.addWidget(self.lbl_machine)

        self.combo_machine = QComboBox()
        self.combo_machine.setMinimumWidth(145)
        self.combo_machine.currentIndexChanged.connect(self._on_machine_changed)
        row_top.addWidget(self.combo_machine)

        self.lbl_bom_file = QLabel(t("rev_compare.lbl_no_bom"))
        self.lbl_bom_file.setFont(QFont("Calibri", 9, QFont.Weight.Bold))
        row_top.addWidget(self.lbl_bom_file)

        self.btn_browse_bom = QPushButton(t("rev_compare.btn_browse_bom"))
        self.btn_browse_bom.setIcon(get_theme_manager().get_styled_icon("folder"))
        self.btn_browse_bom.setAutoDefault(False)
        self.btn_browse_bom.clicked.connect(self._on_browse_bom)
        row_top.addWidget(self.btn_browse_bom)

        self.btn_open_excel = QPushButton(t("rev_compare.btn_open_excel"))
        self.btn_open_excel.setIcon(get_theme_manager().get_styled_icon("file-spreadsheet"))
        self.btn_open_excel.setAutoDefault(False)
        self.btn_open_excel.clicked.connect(self._on_open_in_excel)
        row_top.addWidget(self.btn_open_excel)
        h_vbox.addLayout(row_top)

        # Row 2: Rev List file picker + Rev baseline + Machine filter toggle
        row_rev = QHBoxLayout()
        row_rev.setSpacing(8)

        self.btn_browse_rev = QPushButton(t("rev_compare.btn_browse_rev"))
        self.btn_browse_rev.setIcon(get_theme_manager().get_styled_icon("folder", color="#FFFFFF"))
        self.btn_browse_rev.setStyleSheet(
            "background-color: #0F766E; color: white; font-weight: bold; padding: 5px 12px; border-radius: 4px;"
        )
        self.btn_browse_rev.setAutoDefault(False)
        self.btn_browse_rev.clicked.connect(self._on_browse_rev_list)
        row_rev.addWidget(self.btn_browse_rev)

        self.lbl_rev_file = QLabel(t("rev_compare.lbl_no_rev"))
        self.lbl_rev_file.setFont(QFont("Calibri", 9, QFont.Weight.Medium))
        row_rev.addWidget(self.lbl_rev_file, 1)

        self.lbl_rev_mode = QLabel(t("rev_compare.lbl_rev_mode"))
        self.lbl_rev_mode.setFont(QFont("Calibri", 9, QFont.Weight.Bold))
        row_rev.addWidget(self.lbl_rev_mode)

        self.combo_rev_mode = QComboBox()
        self.combo_rev_mode.addItem(t("rev_compare.mode_main"), "main")
        self.combo_rev_mode.addItem(t("rev_compare.mode_pre"), "pre")
        self.combo_rev_mode.currentIndexChanged.connect(self._on_compare_option_changed)
        row_rev.addWidget(self.combo_rev_mode)

        self.chk_filter_machine = QCheckBox(t("rev_compare.chk_filter_machine"))
        self.chk_filter_machine.setChecked(True)
        self.chk_filter_machine.toggled.connect(self._on_compare_option_changed)
        row_rev.addWidget(self.chk_filter_machine)

        self.lbl_machine_col_badge = QLabel("")
        self.lbl_machine_col_badge.setFont(QFont("Calibri", 9, QFont.Weight.Bold))
        row_rev.addWidget(self.lbl_machine_col_badge)

        self.btn_reload = QPushButton(t("rev_compare.btn_reload"))
        self.btn_reload.setIcon(get_theme_manager().get_styled_icon("refresh"))
        self.btn_reload.setAutoDefault(False)
        self.btn_reload.clicked.connect(self._on_reload_clicked)
        row_rev.addWidget(self.btn_reload)

        h_vbox.addLayout(row_rev)
        root.addWidget(self.header_frame, 0)

        # 2. KPI Cards Strip
        kpi_row = QHBoxLayout()
        kpi_row.setSpacing(8)
        self.kpi_total = _KpiCard("all_rev_list", "#0284C7")
        self.kpi_ok = _KpiCard("ok", "#059669")
        self.kpi_ng = _KpiCard("ng_only", "#DC2626")
        self.kpi_only_rev = _KpiCard("only_in_rev_list", "#D97706")
        self.kpi_pre_diff = _KpiCard("pre_diff_main", "#0D9488")
        self.kpi_only_r3 = _KpiCard("only_in_r3", "#64748B")
        self._kpi_cards = [
            self.kpi_total,
            self.kpi_ok,
            self.kpi_ng,
            self.kpi_only_rev,
            self.kpi_pre_diff,
            self.kpi_only_r3,
        ]
        for card in self._kpi_cards:
            card.clicked.connect(self._on_kpi_clicked)
            kpi_row.addWidget(card, 1)
        root.addLayout(kpi_row, 0)

        # 3. Search & Filter Bar
        filter_bar = QHBoxLayout()
        filter_bar.setSpacing(8)

        self.txt_search = QLineEdit()
        self.txt_search.setPlaceholderText(t("rev_compare.ph_search"))
        self.txt_search.setClearButtonEnabled(True)
        self.txt_search.textChanged.connect(self._apply_filters)
        filter_bar.addWidget(self.txt_search, 3)

        self.lbl_status_filter = QLabel(t("rev_compare.lbl_status_filter"))
        filter_bar.addWidget(self.lbl_status_filter)

        self.combo_status_filter = QComboBox()
        self._populate_status_options()
        self.combo_status_filter.currentIndexChanged.connect(self._apply_filters)
        filter_bar.addWidget(self.combo_status_filter, 2)

        self.lbl_unit_filter = QLabel(t("rev_compare.lbl_unit_filter"))
        filter_bar.addWidget(self.lbl_unit_filter)

        self.combo_unit_filter = QComboBox()
        self.combo_unit_filter.addItem(t("rev_compare.filter_all_units"), "__ALL__")
        self.combo_unit_filter.currentIndexChanged.connect(self._apply_filters)
        filter_bar.addWidget(self.combo_unit_filter, 2)

        self.lbl_shown_count = QLabel(t("rev_compare.lbl_shown_count", shown=0, total=0))
        self.lbl_shown_count.setFont(QFont("Calibri", 9, QFont.Weight.Bold))
        filter_bar.addWidget(self.lbl_shown_count)

        root.addLayout(filter_bar, 0)

        # 4. Main Comparison Table
        self.compare_table = QTableWidget(0, 12)
        self._set_table_headers()
        setup_interactive_table(
            self.compare_table,
            default_widths={
                0: 120,
                1: 220,
                2: 120,
                3: 95,
                4: 102,
                5: 102,
                6: 82,
                7: 125,
                8: 140,
                9: 85,
                10: 145,
                11: 205,
            },
            min_widths={0: 95, 1: 140, 2: 90, 4: 85, 5: 85, 6: 70, 7: 100},
            stretch_cols=[1, 11],
        )
        self.compare_table.setAlternatingRowColors(True)
        self.compare_table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.compare_table.setSelectionMode(QAbstractItemView.SelectionMode.SingleSelection)
        self.compare_table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.compare_table.horizontalHeader().setSortIndicator(-1, Qt.SortOrder.AscendingOrder)
        self.compare_table.setSortingEnabled(True)
        root.addWidget(self.compare_table, 1)

        # 5. Bottom Action Bar
        self.bottom_frame = QFrame()
        self.bottom_frame.setObjectName("rev_bottom_frame")
        b_hbox = QHBoxLayout(self.bottom_frame)
        b_hbox.setContentsMargins(10, 6, 10, 6)
        b_hbox.setSpacing(8)

        self.lbl_status_bar = QLabel(t("rev_compare.status_ready"))
        self.lbl_status_bar.setFont(QFont("Calibri", 9))
        b_hbox.addWidget(self.lbl_status_bar, 1)

        self.btn_inject_current = QPushButton(t("rev_compare.btn_inject_current"))
        self.btn_inject_current.setIcon(get_theme_manager().get_styled_icon("save", color="#FFFFFF"))
        self.btn_inject_current.setStyleSheet(
            "background-color: #0284C7; color: white; font-weight: bold; padding: 6px 14px; border-radius: 4px;"
        )
        self.btn_inject_current.setAutoDefault(False)
        self.btn_inject_current.clicked.connect(self._on_inject_current_bom)
        b_hbox.addWidget(self.btn_inject_current)

        self.btn_inject_batch = QPushButton(t("rev_compare.btn_inject_batch", count=0))
        self.btn_inject_batch.setIcon(get_theme_manager().get_styled_icon("layers", color="#FFFFFF"))
        self.btn_inject_batch.setStyleSheet(
            "background-color: #059669; color: white; font-weight: bold; padding: 6px 14px; border-radius: 4px;"
        )
        self.btn_inject_batch.setAutoDefault(False)
        self.btn_inject_batch.clicked.connect(self._on_inject_batch_boms)
        b_hbox.addWidget(self.btn_inject_batch)

        self.btn_export_excel = QPushButton(t("rev_compare.btn_export_excel"))
        self.btn_export_excel.setIcon(get_theme_manager().get_styled_icon("download"))
        self.btn_export_excel.setAutoDefault(False)
        self.btn_export_excel.clicked.connect(self._on_export_excel)
        b_hbox.addWidget(self.btn_export_excel)

        self.btn_close = QPushButton(t("common.close"))
        self.btn_close.setAutoDefault(False)
        self.btn_close.clicked.connect(self.accept)
        b_hbox.addWidget(self.btn_close)

        root.addWidget(self.bottom_frame, 0)

    def _set_table_headers(self) -> None:
        rev_mode = str(self.combo_rev_mode.currentData() or "main") if hasattr(self, "combo_rev_mode") else "main"
        pre_hdr = f"{t('rev_compare.col_rev_pre')} ★" if rev_mode == "pre" else t("rev_compare.col_rev_pre")
        main_hdr = f"{t('rev_compare.col_rev_main')} ★" if rev_mode == "main" else t("rev_compare.col_rev_main")
        self.compare_table.setHorizontalHeaderLabels([
            t("rev_compare.col_code"),
            t("rev_compare.col_name"),
            t("rev_compare.col_unit"),
            t("rev_compare.col_sheet"),
            pre_hdr,
            main_hdr,
            t("rev_compare.col_rev_r3"),
            t("rev_compare.col_status"),
            t("rev_compare.col_delta"),
            t("rev_compare.col_qty"),
            t("rev_compare.col_owners"),
            t("rev_compare.col_notes"),
        ])

    def _populate_status_options(self) -> None:
        prev = self.combo_status_filter.currentData()
        self.combo_status_filter.blockSignals(True)
        self.combo_status_filter.clear()
        opts = [
            ("all_rev_list", "rev_compare.status_all_rev_list"),
            ("ng_only", "rev_compare.status_ng_only"),
            ("ok", "rev_compare.status_ok"),
            ("only_in_rev_list", "rev_compare.status_only_rev"),
            ("pre_diff_main", "rev_compare.status_pre_diff_main"),
            ("blank_design_rev", "rev_compare.status_blank_design"),
            ("only_in_r3", "rev_compare.status_only_r3"),
            ("all_combined", "rev_compare.status_all_combined"),
        ]
        for key, tkey in opts:
            self.combo_status_filter.addItem(t(tkey), key)
        if prev is not None:
            idx = self.combo_status_filter.findData(prev)
            if idx >= 0:
                self.combo_status_filter.setCurrentIndex(idx)
        self.combo_status_filter.blockSignals(False)

    def _populate_machine_combo(self) -> None:
        self.combo_machine.blockSignals(True)
        self.combo_machine.clear()
        has_map = bool(self.machine_bom_map)
        self.lbl_machine.setVisible(has_map)
        self.combo_machine.setVisible(has_map)
        if has_map:
            for m_code, path in self.machine_bom_map.items():
                self.combo_machine.addItem(m_code, str(path))
            if self._initial_machine:
                idx = self.combo_machine.findText(self._initial_machine, Qt.MatchFlag.MatchFixedString)
                if idx >= 0:
                    self.combo_machine.setCurrentIndex(idx)
            if self.bom_path is None and self.combo_machine.count() > 0:
                self.bom_path = Path(self.combo_machine.currentData())
        self.combo_machine.blockSignals(False)

    def _update_file_labels(self) -> None:
        if self.bom_path and self.bom_path.exists():
            self.lbl_bom_file.setText(f"📄 {self.bom_path.name}")
            self.lbl_bom_file.setToolTip(str(self.bom_path))
        else:
            self.lbl_bom_file.setText(t("rev_compare.lbl_no_bom"))
            self.lbl_bom_file.setToolTip("")

        if self.rev_list_path and self.rev_list_path.exists():
            meta_txt = ""
            if self.report and self.report.rev_list_meta.version:
                meta_txt = f" (Ver {self.report.rev_list_meta.version} | {self.report.rev_list_meta.issued_date})"
            self.lbl_rev_file.setText(f"📋 {self.rev_list_path.name}{meta_txt}")
            self.lbl_rev_file.setToolTip(str(self.rev_list_path))
        else:
            self.lbl_rev_file.setText(t("rev_compare.lbl_no_rev"))
            self.lbl_rev_file.setToolTip("")

    def _clear_worker_ref(self, attr: str, expected: Any) -> None:
        if getattr(self, attr, None) is expected:
            setattr(self, attr, None)

    def _update_action_buttons(self) -> None:
        from src.gui.async_scan import is_qthread_running

        has_both = bool(self.bom_path and self.bom_path.exists() and self.rev_list_path and self.rev_list_path.exists())
        busy = is_qthread_running(self._load_worker) or is_qthread_running(self._inject_worker)
        self.btn_reload.setEnabled(has_both and not busy)
        self.btn_inject_current.setEnabled(has_both and not busy)
        self.btn_export_excel.setEnabled(bool(self.report is not None and not busy))
        self.btn_open_excel.setEnabled(bool(self.bom_path and self.bom_path.exists()))

        existing_boms = [p for p in self.machine_bom_map.values() if Path(p).exists()]
        has_batch = len(existing_boms) >= 2 and bool(self.rev_list_path and self.rev_list_path.exists())
        self.btn_inject_batch.setVisible(len(existing_boms) >= 2)
        self.btn_inject_batch.setEnabled(has_batch and not busy)
        self.btn_inject_batch.setText(t("rev_compare.btn_inject_batch", count=len(existing_boms)))

    def _on_machine_changed(self, _idx: int) -> None:
        p_str = self.combo_machine.currentData()
        if p_str:
            self.bom_path = Path(p_str)
            self._update_file_labels()
            if self.rev_list_path and self.rev_list_path.exists():
                self.run_compare()
            else:
                self._update_action_buttons()

    def _on_browse_bom(self) -> None:
        start_dir = safe_dialog_start_dir(self.bom_path.parent if self.bom_path else "")
        fpath, _ = QFileDialog.getOpenFileName(
            self,
            t("rev_compare.dlg_browse_bom"),
            start_dir,
            t("common.file_filter_excel_xls"),
        )
        if not fpath:
            return
        self.bom_path = Path(fpath)
        self._update_file_labels()
        if self.rev_list_path and self.rev_list_path.exists():
            self.run_compare()
        else:
            self._update_action_buttons()

    def _on_browse_rev_list(self) -> None:
        global _LAST_REV_LIST_PATH
        raw_start = (
            self.rev_list_path.parent
            if self.rev_list_path
            else (self.bom_path.parent if self.bom_path else "")
        )
        start_dir = safe_dialog_start_dir(raw_start)
        fpath, _ = QFileDialog.getOpenFileName(
            self,
            t("rev_compare.dlg_browse_rev"),
            start_dir,
            t("common.file_filter_excel_xls"),
        )
        if not fpath:
            return
        self.rev_list_path = Path(fpath)
        _LAST_REV_LIST_PATH = self.rev_list_path
        self._parsed_rev_cache = None
        self._parsed_cache_key = None
        self._update_file_labels()
        if self.bom_path and self.bom_path.exists():
            self.run_compare()
        else:
            self._update_action_buttons()

    def _on_compare_option_changed(self) -> None:
        self._set_table_headers()
        if self.bom_path and self.bom_path.exists() and self.rev_list_path and self.rev_list_path.exists():
            self.run_compare()

    def _on_reload_clicked(self) -> None:
        self._parsed_rev_cache = None
        self._parsed_cache_key = None
        self.run_compare()

    def run_compare(self) -> None:
        """Start background worker to parse and compare Design Rev List vs BOM R3."""
        from src.gui.async_scan import is_qthread_running

        if not (self.bom_path and self.bom_path.exists() and self.rev_list_path and self.rev_list_path.exists()):
            self._update_file_labels()
            self._update_action_buttons()
            return
        if is_qthread_running(self._load_worker):
            return

        rev_mode = str(self.combo_rev_mode.currentData() or "main")
        filter_mach = self.chk_filter_machine.isChecked()
        try:
            st = self.rev_list_path.stat()
            cache_key = (str(self.rev_list_path.resolve()), float(st.st_mtime))
        except OSError:
            cache_key = None
        parsed_cached = self._parsed_rev_cache if (cache_key and cache_key == self._parsed_cache_key) else None

        self.lbl_status_bar.setText(t("rev_compare.status_loading", name=self.rev_list_path.name))
        wk = RevCompareLoadWorker(
            bom_path=self.bom_path,
            rev_list_path=self.rev_list_path,
            rev_mode=rev_mode,
            filter_by_machine=filter_mach,
            parsed_rev_list=parsed_cached,
            parent=self,
        )
        self._load_worker = wk
        wk.finished_ok.connect(self._on_compare_finished)
        wk.failed.connect(self._on_compare_failed)
        wk.finished.connect(lambda w=wk: self._clear_worker_ref("_load_worker", w))
        wk.finished.connect(wk.deleteLater)
        self._update_action_buttons()
        wk.start()

    def _on_compare_finished(self, payload: Any) -> None:
        parsed, report = payload
        self._parsed_rev_cache = parsed
        try:
            st = report.rev_list_path.stat()
            self._parsed_cache_key = (str(report.rev_list_path.resolve()), float(st.st_mtime))
        except OSError:
            self._parsed_cache_key = None

        self.report = report
        self._update_file_labels()
        self._set_table_headers()
        self._refresh_machine_col_badge()
        self._refresh_unit_combo()
        self._refresh_kpi_cards()
        self._apply_filters()
        self._update_action_buttons()

        k = report.kpi
        self.lbl_status_bar.setText(
            t(
                "rev_compare.status_loaded",
                total=k.get("total_rev_list", 0),
                ok=k.get("ok", 0),
                ng=k.get("ng", 0),
                only_rev=k.get("only_in_rev_list", 0),
            )
        )

    def _on_compare_failed(self, err: str) -> None:
        self._update_action_buttons()
        self.lbl_status_bar.setText(t("rev_compare.status_error", error=err))
        QMessageBox.critical(self, t("rev_compare.title"), t("rev_compare.msg_load_error", error=err))

    def _refresh_machine_col_badge(self) -> None:
        if not self.report:
            self.lbl_machine_col_badge.setText("")
            return
        if self.report.matched_machine_col:
            self.lbl_machine_col_badge.setStyleSheet("color: #059669;")
            self.lbl_machine_col_badge.setText(
                t("rev_compare.badge_col_matched", col=self.report.matched_machine_col)
            )
        else:
            self.lbl_machine_col_badge.setStyleSheet("color: #D97706;")
            self.lbl_machine_col_badge.setText(
                t("rev_compare.badge_col_unmatched", code=self.report.machine_code or "-")
            )

    def _refresh_unit_combo(self) -> None:
        prev = self.combo_unit_filter.currentData()
        self.combo_unit_filter.blockSignals(True)
        self.combo_unit_filter.clear()
        self.combo_unit_filter.addItem(t("rev_compare.filter_all_units"), "__ALL__")
        if self.report:
            units = sorted({r.unit for r in self.report.rows if r.unit})
            for u in units:
                self.combo_unit_filter.addItem(u, u)
        if prev:
            idx = self.combo_unit_filter.findData(prev)
            if idx >= 0:
                self.combo_unit_filter.setCurrentIndex(idx)
        self.combo_unit_filter.blockSignals(False)

    def _refresh_kpi_cards(self) -> None:
        is_dark = get_theme_manager().is_dark()
        k = self.report.kpi if self.report else {}
        mapping = [
            (self.kpi_total, "rev_compare.kpi_total", k.get("total_rev_list", 0)),
            (self.kpi_ok, "rev_compare.kpi_ok", k.get("ok", 0)),
            (self.kpi_ng, "rev_compare.kpi_ng", k.get("ng", 0)),
            (self.kpi_only_rev, "rev_compare.kpi_only_rev", k.get("only_in_rev_list", 0)),
            (self.kpi_pre_diff, "rev_compare.kpi_pre_diff", k.get("pre_diff_main", 0)),
            (self.kpi_only_r3, "rev_compare.kpi_only_r3", k.get("only_in_r3", 0)),
        ]
        for card, tkey, val in mapping:
            card.update_content(t(tkey), int(val), is_dark=is_dark, active=(self._active_kpi_key == card.filter_key))

    def _on_kpi_clicked(self, filter_key: str) -> None:
        self._active_kpi_key = filter_key
        idx = self.combo_status_filter.findData(filter_key)
        if idx >= 0:
            self.combo_status_filter.setCurrentIndex(idx)
        self._refresh_kpi_cards()

    def _row_matches_status(self, row: RevCompareRow, st_key: str) -> bool:
        if st_key == "all_rev_list":
            return row.status != "ONLY_IN_R3"
        if st_key == "ng_only":
            return row.status in ("NG_REV_MISMATCH", "NG_R3_REV_BLANK")
        if st_key == "ok":
            return row.status == "OK"
        if st_key == "only_in_rev_list":
            return row.status == "ONLY_IN_REV_LIST"
        if st_key == "pre_diff_main":
            return row.pre_diff_main
        if st_key == "blank_design_rev":
            return row.status == "BLANK_DESIGN_REV"
        if st_key == "only_in_r3":
            return row.status == "ONLY_IN_R3"
        return True

    def _status_text(self, status: str) -> str:
        mapping = {
            "OK": "rev_compare.st_ok",
            "NG_REV_MISMATCH": "rev_compare.st_ng_mismatch",
            "NG_R3_REV_BLANK": "rev_compare.st_ng_r3_blank",
            "ONLY_IN_REV_LIST": "rev_compare.st_only_rev",
            "BLANK_DESIGN_REV": "rev_compare.st_blank_design",
            "ONLY_IN_R3": "rev_compare.st_only_r3",
        }
        return t(mapping.get(status, status))

    def _delta_text(self, row: RevCompareRow) -> str:
        mapping = {
            "r3_older": "rev_compare.delta_r3_older",
            "r3_newer": "rev_compare.delta_r3_newer",
            "alpha_diff": "rev_compare.delta_alpha_diff",
            "r3_blank": "rev_compare.delta_r3_blank",
            "conflict": "rev_compare.delta_conflict",
            "r3_multi_rev": "rev_compare.delta_r3_multi",
        }
        key = mapping.get(row.delta_kind)
        return t(key) if key else ""

    def _apply_filters(self) -> None:
        if self.report is None:
            self.compare_table.setRowCount(0)
            self.lbl_shown_count.setText(t("rev_compare.lbl_shown_count", shown=0, total=0))
            return

        st_key = str(self.combo_status_filter.currentData() or "all_rev_list")
        self._active_kpi_key = st_key
        self._refresh_kpi_cards()

        unit_key = str(self.combo_unit_filter.currentData() or "__ALL__")
        q = self.txt_search.text().strip().lower()

        filtered: list[RevCompareRow] = []
        for r in self.report.rows:
            if not self._row_matches_status(r, st_key):
                continue
            if unit_key != "__ALL__" and r.unit != unit_key:
                continue
            if q:
                hay = " ".join(
                    (r.part_code, r.part_name, r.unit, r.checker, r.cttt_members, r.notes, r.rework_flag)
                ).lower()
                if q not in hay:
                    continue
            filtered.append(r)

        self._filtered_rows = filtered
        self._render_table(filtered)
        total_scope = len(self.report.rows) if st_key in ("all_combined", "only_in_r3") else self.report.kpi.get("total_rev_list", 0)
        self.lbl_shown_count.setText(t("rev_compare.lbl_shown_count", shown=len(filtered), total=total_scope))

    def _render_table(self, rows: list[RevCompareRow]) -> None:
        is_dark = get_theme_manager().is_dark()
        rev_mode = self.report.rev_mode if self.report else str(self.combo_rev_mode.currentData() or "main")
        self.compare_table.setSortingEnabled(False)
        self.compare_table.setUpdatesEnabled(False)
        try:
            self.compare_table.setRowCount(len(rows))
            for r_idx, row in enumerate(rows):
                c0 = QTableWidgetItem(row.part_code)
                c1 = QTableWidgetItem(row.part_name)
                c2 = QTableWidgetItem(row.unit)
                c3 = QTableWidgetItem(row.source_sheet)
                c4 = QTableWidgetItem(row.design_rev_pre or "-")
                c5 = QTableWidgetItem(row.design_rev_main or "-")
                c6 = QTableWidgetItem(row.r3_rev or ("N/A" if row.status == "ONLY_IN_REV_LIST" else "-"))
                c7 = QTableWidgetItem(self._status_text(row.status))
                c8 = QTableWidgetItem(self._delta_text(row))

                qty_disp = f"{_fmt_qty(row.r3_qty)} / {_fmt_qty(row.rev_list_machine_qty)}"
                qty_sort = row.r3_qty if row.r3_qty is not None else (row.rev_list_machine_qty or -1.0)
                c9 = _NumericTableItem(qty_disp, qty_sort)

                owners = row.checker
                if row.cttt_members:
                    owners = f"{owners} | {row.cttt_members}" if owners else row.cttt_members
                c10 = QTableWidgetItem(owners)

                note_txt = f"[Rework: {row.rework_flag}] {row.notes}".strip() if row.rework_flag else row.notes
                c11 = QTableWidgetItem(note_txt)

                for center_item in (c3, c4, c5, c6, c7):
                    center_item.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
                c9.setTextAlignment(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)

                active_rev_item = c4 if rev_mode == "pre" else c5
                active_rev_item.setBackground(QColor("#172554" if is_dark else "#EFF6FF"))
                active_rev_item.setForeground(QColor("#93C5FD" if is_dark else "#1D4ED8"))
                f_act = active_rev_item.font()
                f_act.setBold(True)
                active_rev_item.setFont(f_act)

                if row.pre_diff_main:
                    c4.setForeground(QColor("#2DD4BF" if is_dark else "#0F766E"))
                    f4 = c4.font()
                    f4.setBold(True)
                    c4.setFont(f4)

                # Color highlighting by comparison status
                if row.status in ("NG_REV_MISMATCH", "NG_R3_REV_BLANK"):
                    c7.setForeground(QColor("#F87171" if is_dark else "#B91C1C"))
                    c7.setBackground(QColor("#451A1A" if is_dark else "#FEE2E2"))
                    f = c7.font()
                    f.setBold(True)
                    c7.setFont(f)
                elif row.status == "OK":
                    c7.setForeground(QColor("#34D399" if is_dark else "#15803D"))
                elif row.status == "ONLY_IN_REV_LIST":
                    c7.setForeground(QColor("#FBBF24" if is_dark else "#B45309"))
                    c7.setBackground(QColor("#3B2809" if is_dark else "#FEF3C7"))

                for col_i, item in enumerate((c0, c1, c2, c3, c4, c5, c6, c7, c8, c9, c10, c11)):
                    self.compare_table.setItem(r_idx, col_i, item)
        finally:
            self.compare_table.setUpdatesEnabled(True)
            self.compare_table.horizontalHeader().setSortIndicator(-1, Qt.SortOrder.AscendingOrder)
            self.compare_table.setSortingEnabled(True)

    def _on_inject_current_bom(self) -> None:
        if not (self.bom_path and self.bom_path.exists() and self.rev_list_path and self.rev_list_path.exists()):
            return
        reply = QMessageBox.question(
            self,
            t("rev_compare.msg_confirm_inject_title"),
            t("rev_compare.msg_confirm_inject_single", bom=self.bom_path.name),
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            QMessageBox.StandardButton.Yes,
        )
        if reply != QMessageBox.StandardButton.Yes:
            return
        self._start_inject([self.bom_path])

    def _on_inject_batch_boms(self) -> None:
        if not (self.rev_list_path and self.rev_list_path.exists()):
            return
        targets = [Path(p) for p in self.machine_bom_map.values() if Path(p).exists()]
        if not targets:
            return
        reply = QMessageBox.question(
            self,
            t("rev_compare.msg_confirm_inject_title"),
            t("rev_compare.msg_confirm_inject_batch", count=len(targets)),
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            QMessageBox.StandardButton.Yes,
        )
        if reply != QMessageBox.StandardButton.Yes:
            return
        self._start_inject(targets)

    def _start_inject(self, paths: list[Path]) -> None:
        from src.gui.async_scan import is_qthread_running

        if self.rev_list_path is None:
            return
        if is_qthread_running(self._inject_worker):
            return

        rev_mode = str(self.combo_rev_mode.currentData() or "main")
        filter_mach = self.chk_filter_machine.isChecked()
        self.lbl_status_bar.setText(t("rev_compare.status_injecting", idx=1, total=len(paths), name=paths[0].name))
        wk = RevSheetInjectWorker(
            bom_paths=paths,
            rev_list_path=self.rev_list_path,
            rev_mode=rev_mode,
            filter_by_machine=filter_mach,
            parsed_rev_list=self._parsed_rev_cache,
            parent=self,
        )
        self._inject_worker = wk
        wk.progress.connect(
            lambda idx, tot, name: self.lbl_status_bar.setText(
                t("rev_compare.status_injecting", idx=idx, total=tot, name=name)
            )
        )
        wk.finished_ok.connect(self._on_inject_finished)
        wk.failed.connect(self._on_inject_failed)
        wk.finished.connect(lambda w=wk: self._clear_worker_ref("_inject_worker", w))
        wk.finished.connect(wk.deleteLater)
        self._update_action_buttons()
        wk.start()

    def _on_inject_finished(self, results: list[RevSheetInjectResult]) -> None:
        self._update_action_buttons()
        ok_list = [r for r in results if not r.error]
        err_list = [r for r in results if r.error]

        for r in ok_list:
            self.sheet_injected.emit(str(r.bom_path), r.rows_written)

        if err_list and not ok_list:
            msg = "\n".join(f"- {r.bom_path.name}: {r.error}" for r in err_list)
            self.lbl_status_bar.setText(t("rev_compare.status_inject_err", count=len(err_list)))
            QMessageBox.critical(self, t("rev_compare.title"), t("rev_compare.msg_inject_err", error=msg))
            return

        total_rows = sum(r.rows_written for r in ok_list)
        total_ng = sum(r.ng_count for r in ok_list)
        summary_lines = [
            t(
                "rev_compare.inject_detail_line",
                name=r.bom_path.name,
                rows=r.rows_written,
                ok=r.ok_count,
                ng=r.ng_count,
                missing=r.only_rev_list_count,
            )
            for r in ok_list[:12]
        ]
        if err_list:
            summary_lines.extend(f"• {r.bom_path.name}: {r.error}" for r in err_list)

        self.lbl_status_bar.setText(
            t("rev_compare.status_inject_ok", ok=len(ok_list), total=len(results), ng=total_ng)
        )
        QMessageBox.information(
            self,
            t("rev_compare.msg_inject_done_title"),
            t(
                "rev_compare.msg_inject_done_body",
                ok=len(ok_list),
                total=len(results),
                rows=total_rows,
                ng=total_ng,
                details="\n".join(summary_lines),
            ),
        )

    def _on_inject_failed(self, err: str) -> None:
        self._update_action_buttons()
        self.lbl_status_bar.setText(t("rev_compare.status_error", error=err))
        QMessageBox.critical(self, t("rev_compare.title"), t("rev_compare.msg_inject_err", error=err))

    def _on_export_excel(self) -> None:
        if self.report is None:
            return
        stem = self.bom_path.stem if self.bom_path else "RevCompare"
        raw_default = self.bom_path.parent / f"{stem}_SoSanhRev.xlsx" if self.bom_path else f"{stem}_SoSanhRev.xlsx"
        default_dir = safe_dialog_start_dir(raw_default, allow_filename=True)
        out_path, _ = QFileDialog.getSaveFileName(
            self,
            t("rev_compare.dlg_export_title"),
            default_dir,
            t("common.file_filter_xlsx"),
        )
        if not out_path:
            return
        try:
            saved = export_rev_compare_to_excel(self.report, out_path, rows_to_export=self._filtered_rows)
            QMessageBox.information(self, t("rev_compare.title"), t("rev_compare.msg_export_ok", path=str(saved)))
        except Exception as ex:
            QMessageBox.critical(
                self, t("rev_compare.title"), t("rev_compare.msg_export_err", error=sanitize_error_for_user(ex))
            )

    def _on_open_in_excel(self) -> None:
        if not self.bom_path or not self.bom_path.exists():
            return
        try:
            if os.name == "nt":
                os.startfile(str(self.bom_path))
            else:
                subprocess.Popen(["xdg-open", str(self.bom_path)])
        except Exception as ex:
            logger.warning("Could not open Excel file %s: %s", self.bom_path, ex)

    def retranslate_ui(self, _lang: str | None = None) -> None:
        self.setWindowTitle(t("rev_compare.title"))
        self.title_lbl.setText(t("rev_compare.header_title"))
        self.sub_lbl.setText(t("rev_compare.header_subtitle"))
        self.lbl_machine.setText(t("rev_compare.lbl_machine"))
        self.btn_browse_bom.setText(t("rev_compare.btn_browse_bom"))
        self.btn_open_excel.setText(t("rev_compare.btn_open_excel"))
        self.btn_browse_rev.setText(t("rev_compare.btn_browse_rev"))
        self.lbl_rev_mode.setText(t("rev_compare.lbl_rev_mode"))
        if self.combo_rev_mode.count() >= 2:
            self.combo_rev_mode.setItemText(0, t("rev_compare.mode_main"))
            self.combo_rev_mode.setItemText(1, t("rev_compare.mode_pre"))
        self.chk_filter_machine.setText(t("rev_compare.chk_filter_machine"))
        self.btn_reload.setText(t("rev_compare.btn_reload"))
        self.txt_search.setPlaceholderText(t("rev_compare.ph_search"))
        self.lbl_status_filter.setText(t("rev_compare.lbl_status_filter"))
        self.lbl_unit_filter.setText(t("rev_compare.lbl_unit_filter"))
        self._populate_status_options()
        self._set_table_headers()
        self.btn_inject_current.setText(t("rev_compare.btn_inject_current"))
        self.btn_export_excel.setText(t("rev_compare.btn_export_excel"))
        self.btn_close.setText(t("common.close"))
        self._update_file_labels()
        self._refresh_unit_combo()
        self._refresh_machine_col_badge()
        self._refresh_kpi_cards()
        self._apply_filters()
        self._update_action_buttons()
        if self.report is None:
            self.lbl_shown_count.setText(t("rev_compare.lbl_shown_count", shown=0, total=0))
            self.lbl_status_bar.setText(t("rev_compare.status_ready"))
        else:
            k = self.report.kpi
            self.lbl_status_bar.setText(
                t(
                    "rev_compare.status_loaded",
                    total=k.get("total_rev_list", 0),
                    ok=k.get("ok", 0),
                    ng=k.get("ng", 0),
                    only_rev=k.get("only_in_rev_list", 0),
                )
            )

    def _on_theme_changed(self, _theme: str) -> None:
        self._apply_theme()
        self._refresh_kpi_cards()
        if self._filtered_rows:
            self._render_table(self._filtered_rows)

    def _apply_theme(self) -> None:
        is_dark = get_theme_manager().is_dark()
        bg = "#0B0F17" if is_dark else "#F8FAFC"
        card_bg = "#151D2A" if is_dark else "#FFFFFF"
        border = "#2A374A" if is_dark else "#CBD5E1"
        text = "#F1F5F9" if is_dark else "#0F172A"
        muted = "#94A3B8" if is_dark else "#64748B"
        alt_bg = "#1A2436" if is_dark else "#F1F5F9"
        sel_bg = "#1E3A5F" if is_dark else "#DBEAFE"

        self.title_lbl.setStyleSheet(f"color: {text}; background: transparent;")
        self.sub_lbl.setStyleSheet(f"color: {muted}; background: transparent;")
        self.setStyleSheet(
            f"""
            RevListCompareDialog, QDialog {{ background-color: {bg}; color: {text}; }}
            QFrame#rev_header_frame, QFrame#rev_bottom_frame {{
                background-color: {card_bg};
                border: 1px solid {border};
                border-radius: 6px;
            }}
            QLabel, QCheckBox {{ color: {text}; background: transparent; }}
            QLineEdit, QComboBox {{
                background-color: {card_bg};
                color: {text};
                border: 1px solid {border};
                border-radius: 4px;
                padding: 4px 8px;
            }}
            QTableWidget {{
                background-color: {card_bg};
                alternate-background-color: {alt_bg};
                color: {text};
                border: 1px solid {border};
                gridline-color: {border};
            }}
            QTableWidget::item:selected {{
                background-color: {sel_bg};
                color: {text};
            }}
            QHeaderView::section {{
                background-color: {alt_bg};
                color: {muted};
                font-weight: 600;
                border: 1px solid {border};
                padding: 4px 6px;
            }}
            QPushButton {{
                background-color: {alt_bg};
                color: {text};
                border: 1px solid {border};
                border-radius: 4px;
                padding: 5px 10px;
            }}
            QPushButton:hover {{
                border-color: #0284C7;
            }}
            """
        )
