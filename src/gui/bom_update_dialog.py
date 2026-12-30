"""BOM Update Dialog (Cập Nhật BOM Mới - PLM & SAP R3).

Direct implementation and modernization of Buttons 7 & 8 from legacy PE Dept VBA:
- Nút 7: '7. Cập nhật PLM mới' (Sub capnhat_PLM):
  * Ingests new PLM Teamcenter file into target BOM comparison workbook.
  * Archives current Sheet 'PLM' to 'PLM_old' (or 'PLM_old_1', 'PLM_old_2'...).
  * Vectorized legacy ham_match_index_mix inherits:
    - Col O: Giải thích (Explanation)
    - Col P: Người phụ trách (Engineer)
    - Col Q: Quản lý check (Manager review status)
  * Moves processed PLM file into 'capnhat\\old\\'.
  * Refreshes Pivot Table pivot_table_plm.
- Nút 8: '8. Cập nhật R3 mới' (Sub capnhat_R3):
  * Ingests new SAP R3 CS12 file into target BOM workbook.
  * Normalizes column structures (supports both Virgo CS12 and standard layout).
  * Moves processed R3 file into 'capnhat\\old\\'.
  * Rebuilds PivotTable3 at W1 and refreshes Pivot cache.
- Standalone / Multi-entry usage:
  * Can be triggered from Main Toolbar, Tools menu (Ctrl+U), Member View, or Leader View.
  * Supports auto-scanning machine folder (identical to VBA) or custom file selection.
  * Non-blocking background execution with live log console.
"""

from __future__ import annotations

import logging
import os
from pathlib import Path
import shutil
import subprocess
from typing import Any, Optional

from PyQt6.QtCore import QObject, Qt, QThread, QTimer, pyqtSignal, pyqtSlot
from PyQt6.QtGui import QColor, QFont
from PyQt6.QtWidgets import (
    QApplication,
    QButtonGroup,
    QCheckBox,
    QDialog,
    QFileDialog,
    QFrame,
    QGroupBox,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QMessageBox,
    QPlainTextEdit,
    QProgressBar,
    QPushButton,
    QRadioButton,
    QSplitter,
    QVBoxLayout,
    QWidget,
)

from src.core.inheritance_engine import InheritanceEngine, InheritanceSummary
from src.core.path_utils import (
    get_app_base_dir,
    is_incomplete_unc_path,
    is_unc_path,
    resolve_accessible_unc_path,
    safe_dialog_start_dir,
    safe_is_dir,
    safe_is_file,
)
from src.gui.async_scan import GenerationalScanController, should_run_async
from src.gui.styles import (
    apply_smart_dialog_geometry,
    ensure_window_fits_screen,
    get_theme_manager,
)
from src.ui.i18n import get_i18n, sanitize_error_for_user, t

logger = logging.getLogger(__name__)


class BOMUpdateWorker(QThread):
    """Worker thread running BOM update operations without blocking the GUI."""

    progress_signal = pyqtSignal(int, str)
    log_signal = pyqtSignal(str)
    finished_signal = pyqtSignal(bool, str, dict)

    def __init__(
        self,
        bom_file: Path,
        plm_file: Optional[Path] = None,
        r3_file: Optional[Path] = None,
        do_plm: bool = True,
        do_r3: bool = False,
        archive_raw_files: bool = True,
        parent: Optional[QObject] = None,
    ) -> None:
        super().__init__(parent)
        self.bom_file = bom_file
        self.plm_file = plm_file
        self.r3_file = r3_file
        self.do_plm = do_plm
        self.do_r3 = do_r3
        self.archive_raw_files = archive_raw_files

    def run(self) -> None:
        engine = InheritanceEngine()
        results: dict[str, Any] = {}
        total_steps = (1 if self.do_plm else 0) + (1 if self.do_r3 else 0)
        current_step = 0

        self.log_signal.emit(t("bom_update.log.start", name=self.bom_file.name))
        self.log_signal.emit(t("bom_update.log.folder_path", path=self.bom_file.parent))

        archive_dir = self.bom_file.parent / "capnhat" / "old"
        if self.archive_raw_files:
            archive_dir.mkdir(parents=True, exist_ok=True)
            self.log_signal.emit(t("bom_update.log.archive_dir", path=archive_dir))

        # 1. Update PLM (Button 7 VBA)
        if self.do_plm:
            current_step += 1
            self.progress_signal.emit(int((current_step / total_steps) * 50), t("bom_update.progress.plm"))
            self.log_signal.emit("=" * 60)
            self.log_signal.emit(t("bom_update.log.plm_banner"))

            if not self.plm_file or not self.plm_file.is_file():
                err_msg = t("bom_update.msg.plm_missing_body")
                self.log_signal.emit(t("bom_update.log.error_line", error=err_msg))
                self.finished_signal.emit(False, err_msg, results)
                return

            self.log_signal.emit(t("bom_update.log.plm_file", name=self.plm_file.name))
            try:
                self.log_signal.emit(t("bom_update.log.plm_reading"))
                summary: InheritanceSummary = engine.update_workbook_with_inheritance(
                    workbook_path=self.bom_file,
                    new_plm_data=self.plm_file,
                    archive_dir=archive_dir if self.archive_raw_files else None,
                    source_raw_file=self.plm_file if self.archive_raw_files else None,
                )
                results["plm"] = summary
                if not summary.success:
                    err_msg = t(
                        "bom_update.log.plm_failed",
                        error=summary.message or t("common.unknown_error"),
                    )
                    self.log_signal.emit(t("bom_update.log.error_line", error=err_msg))
                    self.finished_signal.emit(False, err_msg, results)
                    return
                self.log_signal.emit(t("bom_update.log.plm_inherited", count=summary.inherited_count))
                self.log_signal.emit(t("bom_update.log.plm_total_new", count=summary.total_new_parts))
                self.log_signal.emit(t("bom_update.log.archived_sheet", sheet=summary.archived_sheet_name))
                if summary.archived_files:
                    self.log_signal.emit(t("bom_update.log.plm_raw_saved", name=summary.archived_files[0].name))
                self.log_signal.emit(t("bom_update.log.plm_pivot_done"))
            except Exception as exc:
                logger.error("Error updating PLM: %s", exc, exc_info=True)
                safe_err = sanitize_error_for_user(exc, "ERR_PLM_UPDATE")
                err_msg = t("bom_update.log.plm_failed", error=safe_err)
                self.log_signal.emit(t("bom_update.log.error_line", error=err_msg))
                self.finished_signal.emit(False, err_msg, results)
                return

        # 2. Update R3 (Button 8 VBA)
        if self.do_r3:
            current_step += 1
            self.progress_signal.emit(int((current_step / total_steps) * 100), t("bom_update.progress.r3"))
            self.log_signal.emit("=" * 60)
            self.log_signal.emit(t("bom_update.log.r3_banner"))

            if not self.r3_file or not self.r3_file.is_file():
                err_msg = t("bom_update.msg.r3_missing_body")
                self.log_signal.emit(t("bom_update.log.error_line", error=err_msg))
                self.finished_signal.emit(False, err_msg, results)
                return

            self.log_signal.emit(t("bom_update.log.r3_file", name=self.r3_file.name))
            try:
                self.log_signal.emit(t("bom_update.log.r3_reading"))
                summary_r3: InheritanceSummary = engine.update_r3_in_workbook(
                    workbook_path=self.bom_file,
                    new_r3_data=self.r3_file,
                    archive_dir=archive_dir if self.archive_raw_files else None,
                    source_raw_file=self.r3_file if self.archive_raw_files else None,
                )
                results["r3"] = summary_r3
                if not summary_r3.success:
                    err_msg = t(
                        "bom_update.log.r3_failed",
                        error=summary_r3.message or t("common.unknown_error"),
                    )
                    self.log_signal.emit(t("bom_update.log.error_line", error=err_msg))
                    self.finished_signal.emit(False, err_msg, results)
                    return
                self.log_signal.emit(t("bom_update.log.r3_updated", count=summary_r3.total_new_parts))
                self.log_signal.emit(t("bom_update.log.archived_sheet", sheet=summary_r3.archived_sheet_name))
                if summary_r3.archived_files:
                    self.log_signal.emit(t("bom_update.log.r3_raw_saved", name=summary_r3.archived_files[0].name))
                self.log_signal.emit(t("bom_update.log.r3_pivot_done"))
            except Exception as exc:
                logger.error("Error updating R3: %s", exc, exc_info=True)
                safe_err = sanitize_error_for_user(exc, "ERR_R3_UPDATE")
                err_msg = t("bom_update.log.r3_failed", error=safe_err)
                self.log_signal.emit(t("bom_update.log.error_line", error=err_msg))
                self.finished_signal.emit(False, err_msg, results)
                return

        self.progress_signal.emit(100, t("bom_update.progress.done"))
        self.log_signal.emit("=" * 60)
        self.log_signal.emit(t("bom_update.log.all_done"))
        self.finished_signal.emit(True, t("bom_update.progress.done"), results)


class BOMUpdateDialog(QDialog):
    """High-productivity dialog implementing legacy VBA Buttons 7 & 8 for BOM updates."""

    def __init__(
        self,
        parent: Optional[QWidget] = None,
        initial_dir: Optional[Path] = None,
        initial_bom_file: Optional[Path] = None,
    ) -> None:
        super().__init__(parent)
        self.setWindowTitle(t("bom_update.title"))
        self.theme_mgr = get_theme_manager()

        self.current_dir: Optional[Path] = initial_dir
        self.current_bom_file: Optional[Path] = initial_bom_file
        self.current_plm_file: Optional[Path] = None
        self.current_r3_file: Optional[Path] = None
        self._worker: Optional[BOMUpdateWorker] = None
        self._scan_ctrl = GenerationalScanController(self)
        self._folder_debounce_timer = QTimer(self)
        self._folder_debounce_timer.setSingleShot(True)
        self._folder_debounce_timer.setInterval(450)
        self._folder_debounce_timer.timeout.connect(self._on_folder_debounce_timeout)

        self._init_ui()
        self.theme_mgr.theme_changed.connect(self._apply_theme_styles)
        self._apply_theme_styles()
        self._is_compact = apply_smart_dialog_geometry(
            self,
            ideal_w=880,
            ideal_h=640,
            min_w=660,
            min_h=480,
            max_w_ratio=0.94,
            max_h_ratio=0.88,
            margin_bottom=20,
        )
        get_i18n().subscribe(self.retranslate_ui)

        init_folder: Optional[Path] = None
        if self.current_dir and not is_incomplete_unc_path(self.current_dir):
            resolved = resolve_accessible_unc_path(self.current_dir, timeout=0.3) if is_unc_path(self.current_dir) else str(self.current_dir)
            if resolved and safe_is_dir(resolved):
                init_folder = Path(resolved)
        elif self.current_bom_file and not is_incomplete_unc_path(self.current_bom_file):
            resolved_f = resolve_accessible_unc_path(self.current_bom_file, timeout=0.3) if is_unc_path(self.current_bom_file) else str(self.current_bom_file)
            if resolved_f and safe_is_file(resolved_f):
                init_folder = Path(resolved_f).parent

        if init_folder is not None:
            self.txt_folder.blockSignals(True)
            self.txt_folder.setText(str(init_folder))
            self.txt_folder.blockSignals(False)
            self._scan_folder(init_folder, allow_pickup=False)

    def _cleanup_resources(self) -> None:
        if hasattr(self, "_folder_debounce_timer"):
            self._folder_debounce_timer.stop()
        if hasattr(self, "_scan_ctrl"):
            self._scan_ctrl.dispose()
        worker = getattr(self, "_worker", None)
        if worker is not None:
            self._worker = None
            from src.gui.async_scan import detach_running_qthread

            detach_running_qthread(
                worker,
                wait_ms=1000,
                signals=(worker.progress_signal, worker.log_signal, worker.finished_signal),
            )
        try:
            self.theme_mgr.theme_changed.disconnect(self._apply_theme_styles)
        except Exception:
            pass
        try:
            get_i18n().unsubscribe(self.retranslate_ui)
        except Exception:
            pass

    def done(self, result: int) -> None:
        self._cleanup_resources()
        super().done(result)

    def closeEvent(self, event: Any) -> None:
        self._cleanup_resources()
        super().closeEvent(event)

    def showEvent(self, event: Any) -> None:
        """Ensure dialog is cleanly clamped within available geometry before display."""
        super().showEvent(event)
        ensure_window_fits_screen(self, margin_bottom=20)

    def _init_ui(self) -> None:
        layout = QVBoxLayout(self)
        layout.setContentsMargins(14, 12, 14, 12)
        layout.setSpacing(8)

        # 1. Header Banner
        header = QFrame(self)
        header.setStyleSheet(
            "QFrame { background: qlineargradient(x1:0, y1:0, x2:1, y2:0, stop:0 #1E3A8A, stop:1 #2563EB); "
            "border-radius: 8px; padding: 10px 12px; color: white; }"
        )
        h_layout = QVBoxLayout(header)
        self.lbl_title = QLabel(t("bom_update.header_title"), header)
        self.lbl_title.setStyleSheet("font-size: 14px; font-weight: bold; color: #FFFFFF;")
        h_layout.addWidget(self.lbl_title)

        self.lbl_desc = QLabel(t("bom_update.header_desc"), header)
        self.lbl_desc.setWordWrap(True)
        self.lbl_desc.setStyleSheet("font-size: 11px; color: #E0E7FF; line-height: 1.3;")
        h_layout.addWidget(self.lbl_desc)
        layout.addWidget(header)

        # 2. Mode Selector: Folder Auto-scan vs Custom Files
        self.grp_source = QGroupBox(t("bom_update.group_source"), self)
        src_layout = QVBoxLayout(self.grp_source)
        src_layout.setContentsMargins(10, 10, 10, 8)
        src_layout.setSpacing(6)

        # Folder row
        h_folder = QHBoxLayout()
        self.lbl_folder_prompt = QLabel(t("bom_update.folder_label"), self)
        h_folder.addWidget(self.lbl_folder_prompt)
        self.txt_folder = QLineEdit(self)
        self.txt_folder.setPlaceholderText(t("bom_update.folder_placeholder"))
        self.txt_folder.textChanged.connect(self._on_folder_text_changed)
        self.txt_folder.editingFinished.connect(self._on_folder_editing_finished)
        h_folder.addWidget(self.txt_folder)

        self.btn_browse_folder = QPushButton(t("bom_update.btn_browse_folder"), self)
        self.btn_browse_folder.setIcon(self.theme_mgr.get_styled_icon("folder"))
        self.btn_browse_folder.clicked.connect(self._browse_folder)
        h_folder.addWidget(self.btn_browse_folder)

        self.btn_rescan = QPushButton(t("bom_update.btn_rescan"), self)
        self.btn_rescan.setIcon(self.theme_mgr.get_styled_icon("refresh"))
        self.btn_rescan.clicked.connect(self._on_rescan_clicked)
        h_folder.addWidget(self.btn_rescan)
        src_layout.addLayout(h_folder)

        # Detected files status cards
        self.status_box = QFrame(self.grp_source)
        self.status_box.setObjectName("status_box")
        self.status_box.setMinimumHeight(112)
        s_layout = QVBoxLayout(self.status_box)
        s_layout.setContentsMargins(10, 8, 10, 8)
        s_layout.setSpacing(6)

        # BOM row
        row_bom_w = QWidget(self.status_box)
        row_bom_w.setMinimumHeight(28)
        h_bom = QHBoxLayout(row_bom_w)
        h_bom.setContentsMargins(0, 0, 0, 0)
        h_bom.setSpacing(8)
        self.lbl_title_bom = QLabel(t("bom_update.lbl_bom_file"), row_bom_w)
        self.lbl_title_bom.setMinimumWidth(165)
        h_bom.addWidget(self.lbl_title_bom)
        self.lbl_detected_bom = QLabel(t("common.not_determined"), row_bom_w)
        h_bom.addWidget(self.lbl_detected_bom, 1)
        self.btn_pick_bom = QPushButton(t("common.choose_file"), row_bom_w)
        self.btn_pick_bom.setFixedHeight(26)
        self.btn_pick_bom.setMinimumWidth(80)
        self.btn_pick_bom.clicked.connect(self._pick_custom_bom)
        h_bom.addWidget(self.btn_pick_bom)
        s_layout.addWidget(row_bom_w)

        # PLM row
        row_plm_w = QWidget(self.status_box)
        row_plm_w.setMinimumHeight(28)
        h_plm = QHBoxLayout(row_plm_w)
        h_plm.setContentsMargins(0, 0, 0, 0)
        h_plm.setSpacing(8)
        self.lbl_title_plm = QLabel(t("bom_update.lbl_plm_file"), row_plm_w)
        self.lbl_title_plm.setMinimumWidth(165)
        h_plm.addWidget(self.lbl_title_plm)
        self.lbl_detected_plm = QLabel(t("common.not_determined"), row_plm_w)
        h_plm.addWidget(self.lbl_detected_plm, 1)
        self.btn_pick_plm = QPushButton(t("common.choose_file"), row_plm_w)
        self.btn_pick_plm.setFixedHeight(26)
        self.btn_pick_plm.setMinimumWidth(80)
        self.btn_pick_plm.clicked.connect(self._pick_custom_plm)
        h_plm.addWidget(self.btn_pick_plm)
        s_layout.addWidget(row_plm_w)

        # R3 row
        row_r3_w = QWidget(self.status_box)
        row_r3_w.setMinimumHeight(28)
        h_r3 = QHBoxLayout(row_r3_w)
        h_r3.setContentsMargins(0, 0, 0, 0)
        h_r3.setSpacing(8)
        self.lbl_title_r3 = QLabel(t("bom_update.lbl_r3_file"), row_r3_w)
        self.lbl_title_r3.setMinimumWidth(165)
        h_r3.addWidget(self.lbl_title_r3)
        self.lbl_detected_r3 = QLabel(t("common.not_determined"), row_r3_w)
        h_r3.addWidget(self.lbl_detected_r3, 1)
        self.btn_pick_r3 = QPushButton(t("common.choose_file"), row_r3_w)
        self.btn_pick_r3.setFixedHeight(26)
        self.btn_pick_r3.setMinimumWidth(80)
        self.btn_pick_r3.clicked.connect(self._pick_custom_r3)
        h_r3.addWidget(self.btn_pick_r3)
        s_layout.addWidget(row_r3_w)

        src_layout.addWidget(self.status_box)

        # Options
        self.chk_archive_old = QCheckBox(t("bom_update.chk_archive_old"), self)
        self.chk_archive_old.setChecked(True)
        src_layout.addWidget(self.chk_archive_old)

        layout.addWidget(self.grp_source)

        # 3. Action Buttons (Modern 1:1 VBA Buttons 7 & 8)
        act_box = QFrame(self)
        h_act = QHBoxLayout(act_box)
        h_act.setContentsMargins(0, 0, 0, 0)
        h_act.setSpacing(10)

        # Button 7
        self.btn_run_plm = QPushButton(t("bom_update.btn_run_plm"), self)
        self.btn_run_plm.setIcon(self.theme_mgr.get_styled_icon("refresh"))
        self.btn_run_plm.setToolTip(t("bom_update.btn_run_plm_tooltip"))
        self.btn_run_plm.clicked.connect(lambda: self._start_update(do_plm=True, do_r3=False))
        h_act.addWidget(self.btn_run_plm)

        # Button 8
        self.btn_run_r3 = QPushButton(t("bom_update.btn_run_r3"), self)
        self.btn_run_r3.setIcon(self.theme_mgr.get_styled_icon("refresh"))
        self.btn_run_r3.setToolTip(t("bom_update.btn_run_r3_tooltip"))
        self.btn_run_r3.clicked.connect(lambda: self._start_update(do_plm=False, do_r3=True))
        h_act.addWidget(self.btn_run_r3)

        # Both
        self.btn_run_both = QPushButton(t("bom_update.btn_run_both"), self)
        self.btn_run_both.setIcon(self.theme_mgr.get_styled_icon("rotate-ccw"))
        self.btn_run_both.setToolTip(t("bom_update.btn_run_both_tooltip"))
        self.btn_run_both.clicked.connect(lambda: self._start_update(do_plm=True, do_r3=True))
        h_act.addWidget(self.btn_run_both)

        layout.addWidget(act_box)

        # 4. Progress Bar
        self.progress_bar = QProgressBar(self)
        self.progress_bar.setRange(0, 100)
        self.progress_bar.setValue(0)
        self.progress_bar.setTextVisible(True)
        self.progress_bar.setStyleSheet("QProgressBar { height: 16px; border-radius: 4px; text-align: center; }")
        layout.addWidget(self.progress_bar)

        # 5. Live Console
        self.grp_log = QGroupBox(t("bom_update.group_log"), self)
        log_layout = QVBoxLayout(self.grp_log)
        log_layout.setContentsMargins(8, 8, 8, 8)
        self.txt_log = QPlainTextEdit(self)
        self.txt_log.setReadOnly(True)
        self.txt_log.setMaximumBlockCount(2000)
        self.txt_log.setFont(QFont("Consolas", 10))
        self.txt_log.setMinimumHeight(90)
        self.txt_log.setMaximumHeight(180)
        self.txt_log.setStyleSheet(
            "QPlainTextEdit { background-color: #0F172A; color: #F8FAFC; border: 1px solid #334155; border-radius: 4px; padding: 6px; }"
        )
        log_layout.addWidget(self.txt_log)
        layout.addWidget(self.grp_log, 1)

        # 6. Dedicated Bottom Bar (Guaranteed never clipped)
        bottom_frame = QFrame(self)
        bottom_frame.setMinimumHeight(42)
        h_bot = QHBoxLayout(bottom_frame)
        h_bot.setContentsMargins(0, 4, 0, 0)
        h_bot.setSpacing(10)

        self.btn_open_target_folder = QPushButton(t("bom_update.btn_open_target"), bottom_frame)
        self.btn_open_target_folder.setIcon(self.theme_mgr.get_styled_icon("folder"))
        self.btn_open_target_folder.setMinimumHeight(32)
        self.btn_open_target_folder.clicked.connect(self._open_target_folder)
        h_bot.addWidget(self.btn_open_target_folder)

        self.btn_open_archive_folder = QPushButton(t("bom_update.btn_open_archive"), bottom_frame)
        self.btn_open_archive_folder.setIcon(self.theme_mgr.get_styled_icon("folder"))
        self.btn_open_archive_folder.setMinimumHeight(32)
        self.btn_open_archive_folder.clicked.connect(self._open_archive_folder)
        h_bot.addWidget(self.btn_open_archive_folder)

        self.btn_batch = QPushButton(t("bom_batch.open"), bottom_frame)
        self.btn_batch.setIcon(self.theme_mgr.get_styled_icon("layers"))
        self.btn_batch.setMinimumHeight(32)
        self.btn_batch.clicked.connect(self._open_batch_update)
        h_bot.addWidget(self.btn_batch)

        h_bot.addStretch()

        self.btn_close = QPushButton(t("common.close"), bottom_frame)
        self.btn_close.setMinimumHeight(32)
        self.btn_close.setMinimumWidth(90)
        self.btn_close.clicked.connect(self.close)
        h_bot.addWidget(self.btn_close)

        layout.addWidget(bottom_frame)

    def retranslate_ui(self, *_args: object) -> None:
        """Refresh all UI strings when language changes at runtime."""
        self.setWindowTitle(t("bom_update.title"))
        self.lbl_title.setText(t("bom_update.header_title"))
        self.lbl_desc.setText(t("bom_update.header_desc"))
        self.grp_source.setTitle(t("bom_update.group_source"))
        self.lbl_folder_prompt.setText(t("bom_update.folder_label"))
        self.txt_folder.setPlaceholderText(t("bom_update.folder_placeholder"))
        self.btn_browse_folder.setText(t("bom_update.btn_browse_folder"))
        self.btn_rescan.setText(t("bom_update.btn_rescan"))

        self.lbl_title_bom.setText(t("bom_update.lbl_bom_file"))
        self.lbl_title_plm.setText(t("bom_update.lbl_plm_file"))
        self.lbl_title_r3.setText(t("bom_update.lbl_r3_file"))
        self.btn_pick_bom.setText(t("common.choose_file"))
        self.btn_pick_plm.setText(t("common.choose_file"))
        self.btn_pick_r3.setText(t("common.choose_file"))
        if not self.current_bom_file:
            self.lbl_detected_bom.setText(t("common.not_determined"))
        if not self.current_plm_file:
            self.lbl_detected_plm.setText(t("common.not_determined"))
        if not self.current_r3_file:
            self.lbl_detected_r3.setText(t("common.not_determined"))

        self.chk_archive_old.setText(t("bom_update.chk_archive_old"))
        self.btn_run_plm.setText(t("bom_update.btn_run_plm"))
        self.btn_run_plm.setToolTip(t("bom_update.btn_run_plm_tooltip"))
        self.btn_run_r3.setText(t("bom_update.btn_run_r3"))
        self.btn_run_r3.setToolTip(t("bom_update.btn_run_r3_tooltip"))
        self.btn_run_both.setText(t("bom_update.btn_run_both"))
        self.btn_run_both.setToolTip(t("bom_update.btn_run_both_tooltip"))
        self.grp_log.setTitle(t("bom_update.group_log"))
        self.btn_open_target_folder.setText(t("bom_update.btn_open_target"))
        self.btn_open_archive_folder.setText(t("bom_update.btn_open_archive"))
        self.btn_close.setText(t("common.close"))
        self.btn_batch.setText(t("bom_batch.open"))

    def _apply_theme_styles(self) -> None:
        """Apply high-contrast theme styling across all widgets, buttons, and status cards."""
        is_dark = self.theme_mgr.is_dark()
        if is_dark:
            # Dark mode styling
            self.status_box.setStyleSheet(
                "QFrame#status_box { background-color: #1E293B; border: 1px solid #334155; border-radius: 6px; }"
            )
            label_title_style = "color: #F8FAFC; font-weight: bold; font-size: 12px; background: transparent; border: none;"
            self.lbl_title_bom.setStyleSheet(label_title_style)
            self.lbl_title_plm.setStyleSheet(label_title_style)
            self.lbl_title_r3.setStyleSheet(label_title_style)

            pick_btn_style = (
                "QPushButton { background-color: #334155; color: #F1F5F9; border: 1px solid #475569; "
                "border-radius: 4px; padding: 2px 10px; min-height: 0px; max-height: 26px; font-weight: 500; font-size: 11px; } "
                "QPushButton:hover { background-color: #475569; color: #FFFFFF; }"
            )
            self.btn_pick_bom.setStyleSheet(pick_btn_style)
            self.btn_pick_plm.setStyleSheet(pick_btn_style)
            self.btn_pick_r3.setStyleSheet(pick_btn_style)

            # Action buttons styles for Dark Mode
            self._btn_plm_enabled_style = (
                "QPushButton { background-color: #2563EB; color: #FFFFFF; font-weight: bold; font-size: 12px; "
                "padding: 8px 14px; border-radius: 6px; border: 1px solid #3B82F6; } "
                "QPushButton:hover { background-color: #1D4ED8; }"
            )
            self._btn_plm_disabled_style = (
                "QPushButton { background-color: #1E293B; color: #64748B; font-weight: bold; font-size: 12px; "
                "padding: 8px 14px; border-radius: 6px; border: 1px solid #334155; }"
            )

            self._btn_r3_enabled_style = (
                "QPushButton { background-color: #D97706; color: #FFFFFF; font-weight: bold; font-size: 12px; "
                "padding: 8px 14px; border-radius: 6px; border: 1px solid #F59E0B; } "
                "QPushButton:hover { background-color: #B45309; }"
            )
            self._btn_r3_disabled_style = (
                "QPushButton { background-color: #1E293B; color: #64748B; font-weight: bold; font-size: 12px; "
                "padding: 8px 14px; border-radius: 6px; border: 1px solid #334155; }"
            )

            self._btn_both_enabled_style = (
                "QPushButton { background-color: #7C3AED; color: #FFFFFF; font-weight: bold; font-size: 12px; "
                "padding: 8px 14px; border-radius: 6px; border: 1px solid #8B5CF6; } "
                "QPushButton:hover { background-color: #6D28D9; }"
            )
            self._btn_both_disabled_style = (
                "QPushButton { background-color: #1E293B; color: #64748B; font-weight: bold; font-size: 12px; "
                "padding: 8px 14px; border-radius: 6px; border: 1px solid #334155; }"
            )

            # Bottom buttons
            bot_btn_style = (
                "QPushButton { background-color: #1E293B; color: #F1F5F9; border: 1px solid #334155; "
                "border-radius: 4px; padding: 6px 14px; font-weight: 500; font-size: 12px; } "
                "QPushButton:hover { background-color: #334155; }"
            )
            self.btn_open_target_folder.setStyleSheet(bot_btn_style)
            self.btn_open_archive_folder.setStyleSheet(bot_btn_style)
            self.btn_close.setStyleSheet(
                "QPushButton { background-color: #334155; color: #FFFFFF; border: 1px solid #475569; "
                "border-radius: 4px; padding: 6px 20px; font-weight: bold; font-size: 12px; } "
                "QPushButton:hover { background-color: #475569; }"
            )
        else:
            # Light mode styling
            self.status_box.setStyleSheet(
                "QFrame#status_box { background-color: #F8FAFC; border: 1px solid #CBD5E1; border-radius: 6px; }"
            )
            label_title_style = "color: #0F172A; font-weight: bold; font-size: 12px; background: transparent; border: none;"
            self.lbl_title_bom.setStyleSheet(label_title_style)
            self.lbl_title_plm.setStyleSheet(label_title_style)
            self.lbl_title_r3.setStyleSheet(label_title_style)

            pick_btn_style = (
                "QPushButton { background-color: #E2E8F0; color: #0F172A; border: 1px solid #CBD5E1; "
                "border-radius: 4px; padding: 2px 10px; min-height: 0px; max-height: 26px; font-weight: 500; font-size: 11px; } "
                "QPushButton:hover { background-color: #CBD5E1; }"
            )
            self.btn_pick_bom.setStyleSheet(pick_btn_style)
            self.btn_pick_plm.setStyleSheet(pick_btn_style)
            self.btn_pick_r3.setStyleSheet(pick_btn_style)

            # Action buttons styles for Light Mode
            self._btn_plm_enabled_style = (
                "QPushButton { background-color: #2563EB; color: #FFFFFF; font-weight: bold; font-size: 12px; "
                "padding: 8px 14px; border-radius: 6px; } "
                "QPushButton:hover { background-color: #1D4ED8; }"
            )
            self._btn_plm_disabled_style = (
                "QPushButton { background-color: #E2E8F0; color: #94A3B8; font-weight: bold; font-size: 12px; "
                "padding: 8px 14px; border-radius: 6px; border: 1px solid #CBD5E1; }"
            )

            self._btn_r3_enabled_style = (
                "QPushButton { background-color: #D97706; color: #FFFFFF; font-weight: bold; font-size: 12px; "
                "padding: 8px 14px; border-radius: 6px; } "
                "QPushButton:hover { background-color: #B45309; }"
            )
            self._btn_r3_disabled_style = (
                "QPushButton { background-color: #E2E8F0; color: #94A3B8; font-weight: bold; font-size: 12px; "
                "padding: 8px 14px; border-radius: 6px; border: 1px solid #CBD5E1; }"
            )

            self._btn_both_enabled_style = (
                "QPushButton { background-color: #7C3AED; color: #FFFFFF; font-weight: bold; font-size: 12px; "
                "padding: 8px 14px; border-radius: 6px; } "
                "QPushButton:hover { background-color: #6D28D9; }"
            )
            self._btn_both_disabled_style = (
                "QPushButton { background-color: #E2E8F0; color: #94A3B8; font-weight: bold; font-size: 12px; "
                "padding: 8px 14px; border-radius: 6px; border: 1px solid #CBD5E1; }"
            )

            # Bottom buttons
            bot_btn_style = (
                "QPushButton { background-color: #F1F5F9; color: #0F172A; border: 1px solid #CBD5E1; "
                "border-radius: 4px; padding: 6px 14px; font-weight: 500; font-size: 12px; } "
                "QPushButton:hover { background-color: #E2E8F0; }"
            )
            self.btn_open_target_folder.setStyleSheet(bot_btn_style)
            self.btn_open_archive_folder.setStyleSheet(bot_btn_style)
            self.btn_close.setStyleSheet(
                "QPushButton { background-color: #0F172A; color: #FFFFFF; border: 1px solid #334155; "
                "border-radius: 4px; padding: 6px 20px; font-weight: bold; font-size: 12px; } "
                "QPushButton:hover { background-color: #1E293B; }"
            )

        self._update_button_states()
        self._update_status_labels_styling()

    def _update_status_labels_styling(self) -> None:
        """Apply theme-appropriate contrast colors to file detection status labels (cached, no SMB I/O)."""
        is_dark = self.theme_mgr.is_dark()
        # BOM status
        if self.current_bom_file is not None:
            self.lbl_detected_bom.setStyleSheet(
                "color: #4ADE80; font-weight: bold; font-size: 12px;" if is_dark else "color: #16A34A; font-weight: bold; font-size: 12px;"
            )
        else:
            self.lbl_detected_bom.setStyleSheet(
                "color: #F87171; font-weight: bold; font-style: italic; font-size: 12px;" if is_dark else "color: #DC2626; font-weight: bold; font-style: italic; font-size: 12px;"
            )

        # PLM status
        if self.current_plm_file is not None:
            self.lbl_detected_plm.setStyleSheet(
                "color: #60A5FA; font-weight: bold; font-size: 12px;" if is_dark else "color: #2563EB; font-weight: bold; font-size: 12px;"
            )
        else:
            self.lbl_detected_plm.setStyleSheet(
                "color: #94A3B8; font-style: italic; font-size: 12px;" if is_dark else "color: #64748B; font-style: italic; font-size: 12px;"
            )

        # R3 status
        if self.current_r3_file is not None:
            self.lbl_detected_r3.setStyleSheet(
                "color: #FBBF24; font-weight: bold; font-size: 12px;" if is_dark else "color: #D97706; font-weight: bold; font-size: 12px;"
            )
        else:
            self.lbl_detected_r3.setStyleSheet(
                "color: #94A3B8; font-style: italic; font-size: 12px;" if is_dark else "color: #64748B; font-style: italic; font-size: 12px;"
            )

    # =========================================================================
    # Folder Scanning & File Auto-Discovery
    # =========================================================================

    def _browse_folder(self) -> None:
        start_dir = safe_dialog_start_dir(self.txt_folder.text().strip(), fallback=get_app_base_dir())
        selected = QFileDialog.getExistingDirectory(self, t("bom_update.browse_folder_title"), start_dir)
        if selected:
            self._folder_debounce_timer.stop()
            self.txt_folder.blockSignals(True)
            self.txt_folder.setText(selected)
            self.txt_folder.blockSignals(False)
            self._scan_folder(Path(selected), allow_pickup=True)

    def _on_folder_text_changed(self, text: str) -> None:
        """Debounce folder path edits; never run SMB I/O or file moves on individual keystrokes."""
        clean = text.strip().strip('"').strip("'")
        if not clean or is_incomplete_unc_path(clean):
            self._folder_debounce_timer.stop()
            self._scan_ctrl.cancel()
            return
        self._folder_debounce_timer.start()

    def _on_folder_editing_finished(self) -> None:
        self._folder_debounce_timer.stop()
        self._trigger_text_folder_scan()

    def _on_folder_debounce_timeout(self) -> None:
        self._trigger_text_folder_scan()

    def _trigger_text_folder_scan(self) -> None:
        clean = self.txt_folder.text().strip().strip('"').strip("'")
        if not clean or is_incomplete_unc_path(clean):
            return
        # Typing/pasting is strictly read-only: NEVER move/delete outer source files here.
        self._scan_folder(Path(clean), allow_pickup=False)

    def _on_rescan_clicked(self) -> None:
        self._folder_debounce_timer.stop()
        clean = self.txt_folder.text().strip().strip('"').strip("'")
        if not clean or is_incomplete_unc_path(clean):
            return
        self._scan_folder(Path(clean), allow_pickup=True)

    def _auto_pickup_outer_files(self, folder: Path) -> None:
        """Automatically route outer PLM_* / R3_* files into their matching machine code folders (archiving superseded copies to capnhat/old/)."""
        if not folder or not safe_is_dir(folder):
            return

        from src.services.bom_workspace_router import BOMWorkspaceRouter

        router = BOMWorkspaceRouter(max_depth=3)

        # Case A: 'folder' is an outer parent directory containing machine code sub-folders
        skip_low = {
            "capnhat", "old", "old_removed", "plm", "r3", "cttt", "reports",
            "phutrach", "secondsource", "second_source", "data", ".git", "venv",
        }
        subdirs = []
        try:
            with os.scandir(folder) as it:
                for entry in it:
                    name_low = entry.name.lower()
                    if entry.is_dir(follow_symlinks=False) and name_low not in skip_low and not name_low.startswith("backup_before_"):
                        subdirs.append(Path(entry.path))
        except OSError:
            return
        if subdirs:
            router.sync_loose_files_in_directory(
                source_dir=folder,
                workspace_roots=[folder],
                remove_outer_source=True,
            )

        # Case B: 'folder' is a specific Machine Code folder (e.g. 1102YJ3NL0), check folder.parent.
        # Strict exact machine-code matching only (NEVER strip 3-char prefix to avoid mixing 110... MP and T10... prototype BOMs).
        code_up = folder.name.strip().upper()
        if len(code_up) >= 6 and folder.parent and safe_is_dir(folder.parent):
            known_map = {code_up: folder}
            for search_d in (folder.parent, folder.parent / "PLM", folder.parent / "R3"):
                if not safe_is_dir(search_d):
                    continue
                try:
                    with os.scandir(search_d) as it:
                        outer_files = [
                            Path(entry.path)
                            for entry in it
                            if entry.is_file(follow_symlinks=False)
                            and entry.name.upper().startswith(("PLM", "R3"))
                            and Path(entry.name).suffix.lower() in (".xlsx", ".xlsm", ".xls")
                            and not entry.name.startswith(("~$", ".~"))
                        ]
                except OSError:
                    continue
                for p in outer_files:
                    fname = p.name.upper()
                    if code_up in fname:
                        router.route_file(
                            source_file=p,
                            known_machine_dirs=known_map,
                            workspace_roots=[folder.parent],
                            remove_outer_source=True,
                            explicit_part_code=code_up,
                        )

    def _scan_folder_worker(self, raw_folder: Path, allow_pickup: bool) -> dict[str, Any] | None:
        """Pure filesystem scan worker (safe to run off the Qt UI thread)."""
        from src.services.bom_workspace_router import pick_latest_file

        folder_str = str(raw_folder).strip().strip('"').strip("'")
        if not folder_str or is_incomplete_unc_path(folder_str):
            return None
        if is_unc_path(folder_str):
            resolved = resolve_accessible_unc_path(folder_str, timeout=0.4)
            if not resolved:
                return None
            folder = Path(resolved)
        else:
            folder = Path(folder_str)

        if not safe_is_dir(folder):
            return None

        if allow_pickup:
            self._auto_pickup_outer_files(folder)

        bom_candidates: list[Path] = []
        plm_candidates: list[Path] = []
        r3_candidates: list[Path] = []
        try:
            with os.scandir(folder) as it:
                for entry in it:
                    name = entry.name
                    if name.startswith(("~$", ".~")) or not entry.is_file(follow_symlinks=False):
                        continue
                    up = name.upper()
                    ext = Path(name).suffix.lower()
                    if up.startswith("BOM") and ext in (".xlsx", ".xlsm"):
                        bom_candidates.append(Path(entry.path))
                    elif up.startswith("PLM") and ext in (".xlsx", ".xlsm", ".xls"):
                        plm_candidates.append(Path(entry.path))
                    elif up.startswith("R3") and ext in (".xlsx", ".xlsm", ".xls"):
                        r3_candidates.append(Path(entry.path))
        except OSError:
            return None

        def _pick_with_size(cands: list[Path]) -> tuple[Optional[Path], int]:
            best = pick_latest_file(cands)
            if best is None:
                return None, 0
            try:
                return best, best.stat().st_size // 1024
            except OSError:
                return best, 0

        bom_file, bom_kb = _pick_with_size(bom_candidates)
        plm_file, plm_kb = _pick_with_size(plm_candidates)
        r3_file, r3_kb = _pick_with_size(r3_candidates)
        return {
            "folder": folder,
            "bom_file": bom_file,
            "bom_kb": bom_kb,
            "plm_file": plm_file,
            "plm_kb": plm_kb,
            "r3_file": r3_file,
            "r3_kb": r3_kb,
        }

    def _apply_scan_result(self, payload: dict[str, Any] | None) -> None:
        if payload is None:
            return
        folder: Path = payload["folder"]
        self.current_dir = folder
        self.txt_log.appendPlainText(t("bom_update.log.scanning_folder", path=folder))

        bom_file: Optional[Path] = payload["bom_file"]
        if bom_file is not None:
            self.current_bom_file = bom_file
            self.lbl_detected_bom.setText(
                t("bom_update.status_file_found", name=bom_file.name, size_kb=payload["bom_kb"])
            )
            self.txt_log.appendPlainText(t("bom_update.log.found_bom", name=bom_file.name))
        else:
            self.current_bom_file = None
            self.lbl_detected_bom.setText(t("bom_update.status_bom_not_found"))
            self.txt_log.appendPlainText(t("bom_update.log.bom_not_found"))

        plm_file: Optional[Path] = payload["plm_file"]
        if plm_file is not None:
            self.current_plm_file = plm_file
            self.lbl_detected_plm.setText(
                t("bom_update.status_file_found", name=plm_file.name, size_kb=payload["plm_kb"])
            )
            self.txt_log.appendPlainText(t("bom_update.log.found_plm", name=plm_file.name))
        else:
            self.current_plm_file = None
            self.lbl_detected_plm.setText(t("bom_update.status_plm_not_found"))

        r3_file: Optional[Path] = payload["r3_file"]
        if r3_file is not None:
            self.current_r3_file = r3_file
            self.lbl_detected_r3.setText(
                t("bom_update.status_file_found", name=r3_file.name, size_kb=payload["r3_kb"])
            )
            self.txt_log.appendPlainText(t("bom_update.log.found_r3", name=r3_file.name))
        else:
            self.current_r3_file = None
            self.lbl_detected_r3.setText(t("bom_update.status_r3_not_found"))

        self._update_status_labels_styling()
        self._update_button_states()

    def _scan_folder(
        self,
        folder: Path | None,
        *,
        allow_pickup: bool = False,
        async_scan: bool | None = None,
    ) -> None:
        if folder is None:
            return
        folder_str = str(folder).strip().strip('"').strip("'")
        if not folder_str or is_incomplete_unc_path(folder_str):
            return

        target = Path(folder_str)
        if should_run_async(async_scan):
            self._scan_ctrl.submit(
                lambda f=target, p=allow_pickup: self._scan_folder_worker(f, p),
                on_result=self._apply_scan_result,
            )
            return

        self._scan_ctrl.next_generation()
        payload = self._scan_folder_worker(target, allow_pickup)
        self._apply_scan_result(payload)

    def _pick_custom_bom(self) -> None:
        start = safe_dialog_start_dir(self.current_dir, fallback=get_app_base_dir())
        f, _ = QFileDialog.getOpenFileName(
            self,
            t("bom_update.pick_bom_title"),
            start,
            t("common.filter_excel_xlsx_xlsm"),
        )
        if f:
            p = Path(f)
            self.current_bom_file = p
            self.lbl_detected_bom.setText(f"✓ {p.name}")
            if not self.current_dir:
                self.current_dir = p.parent
                self.txt_folder.blockSignals(True)
                self.txt_folder.setText(str(p.parent))
                self.txt_folder.blockSignals(False)
            self.txt_log.appendPlainText(t("bom_update.log.picked_bom", name=self.current_bom_file.name))
            self._update_status_labels_styling()
            self._update_button_states()

    def _pick_custom_plm(self) -> None:
        start = safe_dialog_start_dir(self.current_dir, fallback=get_app_base_dir())
        f, _ = QFileDialog.getOpenFileName(
            self,
            t("bom_update.pick_plm_title"),
            start,
            t("common.filter_excel_all"),
        )
        if f:
            p = Path(f)
            self.current_plm_file = p
            self.lbl_detected_plm.setText(f"✓ {p.name}")
            self.txt_log.appendPlainText(t("bom_update.log.picked_plm", name=self.current_plm_file.name))
            self._update_status_labels_styling()
            self._update_button_states()

    def _pick_custom_r3(self) -> None:
        start = safe_dialog_start_dir(self.current_dir, fallback=get_app_base_dir())
        f, _ = QFileDialog.getOpenFileName(
            self,
            t("bom_update.pick_r3_title"),
            start,
            t("common.filter_excel_all"),
        )
        if f:
            p = Path(f)
            self.current_r3_file = p
            self.lbl_detected_r3.setText(f"✓ {p.name}")
            self.txt_log.appendPlainText(t("bom_update.log.picked_r3", name=self.current_r3_file.name))
            self._update_status_labels_styling()
            self._update_button_states()

    def _update_button_states(self) -> None:
        has_bom = self.current_bom_file is not None
        has_plm = self.current_plm_file is not None
        has_r3 = self.current_r3_file is not None

        plm_enabled = has_bom and has_plm
        r3_enabled = has_bom and has_r3
        both_enabled = has_bom and (has_plm or has_r3)

        self.btn_run_plm.setEnabled(plm_enabled)
        self.btn_run_plm.setStyleSheet(
            getattr(self, "_btn_plm_enabled_style", "") if plm_enabled else getattr(self, "_btn_plm_disabled_style", "")
        )

        self.btn_run_r3.setEnabled(r3_enabled)
        self.btn_run_r3.setStyleSheet(
            getattr(self, "_btn_r3_enabled_style", "") if r3_enabled else getattr(self, "_btn_r3_disabled_style", "")
        )

        self.btn_run_both.setEnabled(both_enabled)
        self.btn_run_both.setStyleSheet(
            getattr(self, "_btn_both_enabled_style", "") if both_enabled else getattr(self, "_btn_both_disabled_style", "")
        )

    # =========================================================================
    # Execution
    # =========================================================================

    def _start_update(self, do_plm: bool, do_r3: bool) -> None:
        if not self.current_bom_file or not self.current_bom_file.is_file():
            QMessageBox.warning(
                self,
                t("bom_update.msg.bom_missing_title"),
                t("bom_update.msg.bom_missing_body"),
            )
            return

        if do_plm and (not self.current_plm_file or not self.current_plm_file.is_file()):
            QMessageBox.warning(
                self,
                t("bom_update.msg.plm_missing_title"),
                t("bom_update.msg.plm_missing_body"),
            )
            return

        if do_r3 and (not self.current_r3_file or not self.current_r3_file.is_file()):
            QMessageBox.warning(
                self,
                t("bom_update.msg.r3_missing_title"),
                t("bom_update.msg.r3_missing_body"),
            )
            return

        # Disable buttons during work
        self.btn_run_plm.setEnabled(False)
        self.btn_run_r3.setEnabled(False)
        self.btn_run_both.setEnabled(False)
        self.progress_bar.setValue(10)

        wk = BOMUpdateWorker(
            bom_file=self.current_bom_file,
            plm_file=self.current_plm_file if do_plm else None,
            r3_file=self.current_r3_file if do_r3 else None,
            do_plm=do_plm,
            do_r3=do_r3,
            archive_raw_files=self.chk_archive_old.isChecked(),
            parent=self,
        )
        self._worker = wk
        wk.progress_signal.connect(self._on_progress)
        wk.log_signal.connect(self._on_log)
        wk.finished_signal.connect(self._on_finished)
        wk.finished.connect(lambda w=wk: setattr(self, "_worker", None) if getattr(self, "_worker", None) is w else None)
        wk.finished.connect(wk.deleteLater)
        wk.start()

    @pyqtSlot(int, str)
    def _on_progress(self, val: int, msg: str) -> None:
        self.progress_bar.setValue(val)
        self.progress_bar.setFormat(f"%p% - {msg}")

    @pyqtSlot(str)
    def _on_log(self, text: str) -> None:
        self.txt_log.appendPlainText(text)

    @pyqtSlot(bool, str, dict)
    def _on_finished(self, success: bool, message: str, results: dict) -> None:
        self._update_button_states()
        if success:
            detail_lines = []
            if "plm" in results:
                p_sum: InheritanceSummary = results["plm"]
                detail_lines.append(
                    t(
                        "bom_update.msg.detail_plm",
                        inherited=p_sum.inherited_count,
                        sheet=p_sum.archived_sheet_name,
                    )
                )
            if "r3" in results:
                r_sum: InheritanceSummary = results["r3"]
                detail_lines.append(
                    t("bom_update.msg.detail_r3", total=r_sum.total_new_parts)
                )

            QMessageBox.information(
                self,
                t("bom_update.msg.complete_title"),
                t(
                    "bom_update.msg.complete_body",
                    bom_name=self.current_bom_file.name,
                    details="\n".join(detail_lines),
                ),
            )
            # Re-scan folder to update available files
            if self.current_dir:
                self._scan_folder(self.current_dir)
        else:
            QMessageBox.critical(
                self,
                t("bom_update.msg.error_title"),
                t("bom_update.msg.error_body", error=message),
            )

    # =========================================================================
    # Helpers
    # =========================================================================

    def _open_target_folder(self) -> None:
        folder = self.current_dir or (self.current_bom_file.parent if self.current_bom_file else None)
        if folder and folder.is_dir():
            try:
                os.startfile(str(folder))
            except Exception as exc:
                QMessageBox.warning(
                    self,
                    t("msg.error.open_folder_failed_title"),
                    sanitize_error_for_user(exc, "ERR_OPEN_DIR"),
                )
        else:
            QMessageBox.information(
                self,
                t("bom_update.msg.no_folder_title"),
                t("bom_update.msg.no_folder_body"),
            )

    def _open_batch_update(self) -> None:
        """Update many BOMs at once, starting from the folder that contains the current machine."""
        from src.gui.bom_batch_update_dialog import BOMBatchUpdateDialog

        root = self.current_dir
        if root is not None and self.current_bom_file is not None:
            root = root.parent
        dlg = BOMBatchUpdateDialog(self, root_dir=root)
        try:
            dlg.exec()
        finally:
            dlg.deleteLater()
        if self.current_dir:
            self._scan_folder(self.current_dir)

    def _open_archive_folder(self) -> None:
        folder = self.current_dir or (self.current_bom_file.parent if self.current_bom_file else None)
        if folder:
            arch = folder / "capnhat" / "old"
            if arch.is_dir():
                try:
                    os.startfile(str(arch))
                except Exception as exc:
                    QMessageBox.warning(
                        self,
                        t("msg.error.open_folder_failed_title"),
                        sanitize_error_for_user(exc, "ERR_OPEN_DIR"),
                    )
            else:
                QMessageBox.information(
                    self,
                    t("bom_update.msg.no_archive_title"),
                    t("bom_update.msg.no_archive_body", path=arch),
                )
