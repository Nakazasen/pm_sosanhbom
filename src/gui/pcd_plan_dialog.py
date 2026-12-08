"""Dialog for scanning PCD Monthly Production Plan and Auto-generating Project Folders."""

from __future__ import annotations

import datetime
import logging
import os
from pathlib import Path
import shutil
import time
from typing import Any, List, Optional

from PyQt6.QtCore import QDate, QObject, Qt, QThread, pyqtSignal
from PyQt6.QtGui import QColor, QFont, QIcon
from PyQt6.QtWidgets import (
    QAbstractItemView,
    QApplication,
    QCheckBox,
    QComboBox,
    QDateEdit,
    QDialog,
    QFileDialog,
    QGroupBox,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QMessageBox,
    QProgressBar,
    QPushButton,
    QSpinBox,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)

from src.core.member_database import MemberDatabaseManager, get_member_database_manager
from src.core.path_utils import (
    get_app_base_dir,
    is_unc_path,
    resolve_accessible_unc_path,
    safe_dialog_start_dir,
    safe_is_file,
)
from src.gui.styles import (
    apply_smart_dialog_geometry,
    auto_fit_table_columns,
    ensure_window_fits_screen,
    get_theme_manager,
    setup_interactive_table,
)
from src.reporting.outlook_mailer import EmailPreview, OutlookMailer
from src.services.machine_dict_service import DEFAULT_DICT_PATH, MachineDictService, MachineInfo, get_machine_dict_service
from src.services.pcd_plan_service import PCDPlanItem, PCDPlanScanResult, PCDPlanService
from src.ui.i18n import get_i18n, sanitize_error_for_user, t

logger = logging.getLogger(__name__)

DEFAULT_BOM_STORAGE_ROOT = (
    r"\\fstvn01.kdtvn.local\Data\10_Production Engineering Department(製造技術部)\02.製造技術課\PE Dept"
    r"\4A. QUAN LY BOM-TDTK-BOM管理-設計変更\SO SANH PLM-CTTT-R3"
)
DEFAULT_MEMBER_TEMPLATE = (
    r"\\fstvn01.kdtvn.local\Data\00_KDTVN Common(KDTVN共通)\⑤Production Engineering(製造技術)"
    r"\Hang muc can luu\Vinh\Pm_sosanhBOM\formnguoidung.xlsm"
)


class PCDSharePointDownloadWorker(QThread):
    """Background worker to download PCD plan from SharePoint Online using headless Edge."""

    progress = pyqtSignal(str)
    finished = pyqtSignal(Path)
    error = pyqtSignal(str)

    def __init__(self, year: int, month: int, parent: Optional[QObject] = None):
        super().__init__(parent)
        self.year = year
        self.month = month

    def run(self) -> None:
        try:
            from src.services.pcd_sharepoint_automation import download_pcd_plan_from_sharepoint

            file_path = download_pcd_plan_from_sharepoint(
                year=self.year,
                month=self.month,
                progress_callback=lambda msg: self.progress.emit(msg),
            )
            self.finished.emit(file_path)
        except Exception as exc:
            self.error.emit(str(exc))


_ORPHAN_PCD_WORKERS: list[PCDFolderCreateWorker] = []


class PCDFolderCreateWorker(QThread):
    """Background worker that creates PCD project folders and copies missing engineer .xlsm files."""

    progress = pyqtSignal(int, int)
    completed = pyqtSignal(list, list)  # (created_folders: list[Path], errors: list[tuple[Path, Exception]])

    def __init__(
        self,
        jobs: list[dict[str, Any]],
        template_path: Path,
        parent: Optional[QObject] = None,
    ) -> None:
        super().__init__(parent)
        self._jobs = jobs
        self._template_path = template_path

    def run(self) -> None:
        from src.reporting.excel_generator import ensure_valid_xlsm_file

        resolved_tpl: Optional[Path] = None
        if is_unc_path(self._template_path):
            acc = resolve_accessible_unc_path(self._template_path, timeout=0.5)
            if acc and safe_is_file(acc):
                resolved_tpl = Path(acc)
        elif safe_is_file(self._template_path):
            resolved_tpl = self._template_path
        else:
            logger.warning("Default member template not found at %s", self._template_path)

        created_folders: list[Path] = []
        errors: list[tuple[Path, Exception]] = []
        total = len(self._jobs)

        for idx, job in enumerate(self._jobs, start=1):
            if self.isInterruptionRequested():
                break
            target_folder: Path = job["target_folder"]
            engineers: list[str] = job["engineers"]
            a1_text: str = job["a1_text"]
            f1_texts: dict[str, str] = job["f1_texts"]
            try:
                target_folder.mkdir(parents=True, exist_ok=True)
                created_folders.append(target_folder)

                for eng_name in engineers:
                    if self.isInterruptionRequested():
                        break
                    dest_file = target_folder / f"{eng_name}.xlsm"
                    # Never overwrite an existing engineer package (preserve member CTTT work)
                    if dest_file.exists():
                        continue
                    tmp_file = target_folder / f".~{eng_name}_{os.getpid()}.tmp.xlsm"
                    try:
                        if resolved_tpl is not None:
                            shutil.copy2(str(resolved_tpl), str(tmp_file))
                        else:
                            import openpyxl

                            wb = openpyxl.Workbook()
                            try:
                                ws = wb.active
                                ws.title = "CTTT"
                                ws["A1"] = a1_text
                                ws["F1"] = f1_texts.get(eng_name, eng_name)
                                wb.save(str(tmp_file))
                            finally:
                                wb.close()
                        ensure_valid_xlsm_file(tmp_file)
                        tmp_file.replace(dest_file)
                    finally:
                        if tmp_file.exists():
                            try:
                                tmp_file.unlink()
                            except OSError:
                                pass
            except Exception as exc:
                logger.error("Error creating folder %s: %s", target_folder, exc)
                errors.append((target_folder, exc))
            self.progress.emit(idx, total)

        self.completed.emit(created_folders, errors)


class PCDPlanScanDialog(QDialog):
    """Dialog to scan monthly PCD production plan, map machine types, and auto-setup project folders."""

    projects_created = pyqtSignal(list)  # Emits list of created project directories

    def __init__(
        self,
        plan_service: PCDPlanService | None = None,
        dict_service: MachineDictService | None = None,
        mailer: OutlookMailer | None = None,
        db_manager: MemberDatabaseManager | None = None,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self.plan_service = plan_service or PCDPlanService()
        self.dict_service = dict_service or get_machine_dict_service()
        self.mailer = mailer or OutlookMailer()
        app_base = getattr(parent, "app_install_dir", None)
        if app_base is None:
            cand_base = getattr(parent, "base_dir", None)
            app_base = cand_base if (cand_base and not is_unc_path(cand_base)) else get_app_base_dir()
        self.db_manager = db_manager or get_member_database_manager(base_dir=app_base)
        self._create_worker: Optional[PCDFolderCreateWorker] = None
        self._pending_exec_meta: dict[str, Any] = {}
        self._has_wait_cursor: bool = False

        self.setWindowTitle(t("pcd_plan.title"))
        self._scanned_items: list[PCDPlanItem] = []
        self._detected_file_type_key: str = "pcd_plan.file_type_none"
        self._init_ui()
        self._is_compact = apply_smart_dialog_geometry(
            self,
            ideal_w=1020,
            ideal_h=650,
            min_w=750,
            min_h=400,
            max_w_ratio=0.94,
            max_h_ratio=0.86,
            margin_bottom=20,
        )
        self._auto_detect_plan()
        get_i18n().subscribe(self.retranslate_ui)

    def showEvent(self, event: Any) -> None:
        """Ensure dialog is cleanly clamped within available geometry before display."""
        super().showEvent(event)
        ensure_window_fits_screen(self, margin_bottom=20)

    def _restore_wait_cursor(self) -> None:
        if getattr(self, "_has_wait_cursor", False):
            self._has_wait_cursor = False
            if QApplication.overrideCursor() is not None:
                QApplication.restoreOverrideCursor()

    def _cleanup_resources(self) -> None:
        self._restore_wait_cursor()
        try:
            get_i18n().unsubscribe(self.retranslate_ui)
        except Exception:
            pass
        worker = getattr(self, "_create_worker", None)
        if worker is not None:
            self._create_worker = None
            try:
                worker.progress.disconnect(self._on_folder_create_progress)
            except Exception:
                pass
            try:
                worker.completed.disconnect(self._on_folder_create_finished)
            except Exception:
                pass
            try:
                if worker.isRunning():
                    worker.requestInterruption()
                    worker.wait(1000)
                if worker.isRunning():
                    # Detach from dialog so deleteLater() cannot destroy an active QThread.
                    worker.setParent(None)
                    _ORPHAN_PCD_WORKERS.append(worker)
                    worker.finished.connect(
                        lambda w=worker: _ORPHAN_PCD_WORKERS.remove(w)
                        if w in _ORPHAN_PCD_WORKERS
                        else None
                    )
            except Exception:
                pass

    def done(self, result: int) -> None:
        self._cleanup_resources()
        super().done(result)

    def closeEvent(self, event: Any) -> None:
        self._cleanup_resources()
        super().closeEvent(event)

    def _init_ui(self) -> None:
        layout = QVBoxLayout(self)
        layout.setContentsMargins(10, 10, 10, 10)
        layout.setSpacing(8)

        # 1. Top Section: Date & File Selection
        self.top_group = QGroupBox(t("pcd_plan.group_info"))
        top_layout = QVBoxLayout(self.top_group)
        top_layout.setContentsMargins(8, 8, 8, 8)
        top_layout.setSpacing(6)

        h_date = QHBoxLayout()
        self.lbl_year = QLabel(t("pcd_plan.lbl_year"))
        h_date.addWidget(self.lbl_year)
        self.spin_year = QSpinBox()
        self.spin_year.setRange(2020, 2035)
        self.spin_year.setValue(datetime.datetime.now().year)
        h_date.addWidget(self.spin_year)

        self.lbl_month = QLabel(t("pcd_plan.lbl_month"))
        h_date.addWidget(self.lbl_month)
        self.combo_month = QComboBox()
        for m in range(1, 13):
            self.combo_month.addItem(t("pcd_plan.month_item", month=f"{m:02d}"), m)
        self.combo_month.setCurrentIndex(datetime.datetime.now().month - 1)
        h_date.addWidget(self.combo_month)

        self.btn_auto_find = QPushButton(t("pcd_plan.btn_auto_find"))
        self.btn_auto_find.setIcon(get_theme_manager().get_styled_icon("search"))
        self.btn_auto_find.clicked.connect(self._auto_detect_plan)
        h_date.addWidget(self.btn_auto_find)

        h_date.addStretch()

        self.lbl_file_type = QLabel(t("pcd_plan.file_type_none"))
        is_dark = get_theme_manager().is_dark()
        self.lbl_file_type.setStyleSheet(f"font-weight: bold; color: {'#94A3B8' if is_dark else '#666'};")
        h_date.addWidget(self.lbl_file_type)

        top_layout.addLayout(h_date)

        h_file = QHBoxLayout()
        self.lbl_plan_file = QLabel(t("pcd_plan.lbl_plan_file"))
        h_file.addWidget(self.lbl_plan_file)
        self.edit_plan_file = QLineEdit()
        self.edit_plan_file.setPlaceholderText(t("pcd_plan.placeholder_plan_file"))
        h_file.addWidget(self.edit_plan_file, stretch=1)

        self.btn_browse_plan = QPushButton(t("pcd_plan.btn_browse_plan"))
        self.btn_browse_plan.clicked.connect(self._browse_plan_file)
        h_file.addWidget(self.btn_browse_plan)

        self.btn_auto_download = QPushButton(t("pcd_plan.btn_auto_download"))
        self.btn_auto_download.setToolTip(t("pcd_plan.tooltip_auto_download"))
        self.btn_auto_download.setStyleSheet(
            "QPushButton { background-color: #107C41; color: white; font-weight: bold; padding: 4px 12px; border-radius: 4px; }"
            "QPushButton:hover { background-color: #0B5A2F; }"
            "QPushButton:disabled { background-color: #94A3B8; color: #FFFFFF; }"
        )
        self.btn_auto_download.clicked.connect(self._on_auto_download_clicked)
        h_file.addWidget(self.btn_auto_download)

        self.btn_open_sharepoint = QPushButton(t("pcd_plan.btn_open_sharepoint"))
        self.btn_open_sharepoint.setToolTip(t("pcd_plan.tooltip_open_sharepoint"))
        self.btn_open_sharepoint.setStyleSheet(
            "QPushButton { background-color: #0F6CBD; color: white; font-weight: bold; padding: 4px 10px; border-radius: 4px; }"
            "QPushButton:hover { background-color: #115EA3; }"
        )
        self.btn_open_sharepoint.clicked.connect(self._on_open_sharepoint_clicked)
        h_file.addWidget(self.btn_open_sharepoint)

        self.btn_scan = QPushButton(t("pcd_plan.btn_scan"))
        self.btn_scan.setFont(QFont("Calibri", 10, QFont.Weight.Bold))
        self.btn_scan.setStyleSheet("background-color: #0078D4; color: white; padding: 4px 14px; border-radius: 4px;")
        self.btn_scan.clicked.connect(self._on_scan_clicked)
        h_file.addWidget(self.btn_scan)

        top_layout.addLayout(h_file)

        # Progress and status bar for SharePoint download
        h_status = QHBoxLayout()
        self.pbar_download = QProgressBar()
        self.pbar_download.setRange(0, 0)
        self.pbar_download.setFixedHeight(12)
        self.pbar_download.setVisible(False)
        h_status.addWidget(self.pbar_download, stretch=1)

        self.lbl_download_status = QLabel("")
        self.lbl_download_status.setStyleSheet("font-size: 11px;")
        h_status.addWidget(self.lbl_download_status)
        top_layout.addLayout(h_status)

        self.lbl_hint = QLabel(t("pcd_plan.lbl_hint"))
        self.lbl_hint.setWordWrap(True)
        self.lbl_hint.setStyleSheet("color: #94A3B8; font-size: 11px; padding: 2px 4px;")
        top_layout.addWidget(self.lbl_hint)

        layout.addWidget(self.top_group)

        # 2. Results Table: Detected NEW materials
        self.mid_group = QGroupBox(t("pcd_plan.group_results"))
        mid_layout = QVBoxLayout(self.mid_group)
        mid_layout.setContentsMargins(8, 8, 8, 8)
        mid_layout.setSpacing(6)

        h_tools = QHBoxLayout()
        self.btn_select_all = QPushButton(t("common.select_all"))
        self.btn_select_all.clicked.connect(lambda: self._set_all_rows_checked(True))
        self.btn_deselect_all = QPushButton(t("common.deselect_all"))
        self.btn_deselect_all.clicked.connect(lambda: self._set_all_rows_checked(False))
        self.btn_reload_dict = QPushButton(t("pcd_plan.btn_reload_dict"))
        self.btn_reload_dict.setIcon(get_theme_manager().get_styled_icon("refresh"))
        self.btn_reload_dict.clicked.connect(self._reload_dictionary)

        self.btn_add_to_dict = QPushButton(t("pcd_plan.btn_add_to_dict"))
        self.btn_add_to_dict.setToolTip(t("pcd_plan.tooltip_add_to_dict"))
        self.btn_add_to_dict.clicked.connect(self._open_add_to_dict_dialog)

        h_tools.addWidget(self.btn_select_all)
        h_tools.addWidget(self.btn_deselect_all)
        h_tools.addWidget(self.btn_reload_dict)
        h_tools.addWidget(self.btn_add_to_dict)
        h_tools.addStretch()

        self.lbl_stats = QLabel(t("pcd_plan.stats_empty"))
        self.lbl_stats.setStyleSheet(f"font-weight: bold; color: {'#60A5FA' if is_dark else '#1F497D'};")
        h_tools.addWidget(self.lbl_stats)

        mid_layout.addLayout(h_tools)

        self.table = QTableWidget(0, 7)
        self.table.setHorizontalHeaderLabels([
            t("pcd_plan.col_select"),
            t("pcd_plan.col_material"),
            t("pcd_plan.col_machine_code"),
            t("pcd_plan.col_status"),
            t("pcd_plan.col_machine_name"),
            t("pcd_plan.col_phase"),
            t("pcd_plan.col_storage_path"),
        ])
        self.table.setShowGrid(True)
        self.table.verticalHeader().setDefaultSectionSize(30)
        self.table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        setup_interactive_table(
            self.table,
            default_widths={0: 55, 1: 140, 2: 95, 3: 110, 4: 130, 5: 90, 6: 260},
            min_widths={0: 45, 1: 105, 2: 75, 3: 85, 4: 95, 5: 75, 6: 160},
            stretch_cols=[6],
        )

        mid_layout.addWidget(self.table)
        layout.addWidget(self.mid_group)

        # 3. Bottom Action Bar
        self.bot_group = QGroupBox(t("pcd_plan.group_actions"))
        bot_layout = QVBoxLayout(self.bot_group)
        bot_layout.setContentsMargins(8, 6, 8, 6)
        bot_layout.setSpacing(6)

        h_opt = QHBoxLayout()
        self.chk_send_email = QCheckBox(t("pcd_plan.chk_send_email"))
        self.chk_send_email.setChecked(True)
        h_opt.addWidget(self.chk_send_email)

        self.chk_test_mode = QCheckBox(t("pcd_plan.chk_test_mode"))
        self.chk_test_mode.setChecked(True)
        h_opt.addWidget(self.chk_test_mode)

        h_opt.addStretch()
        bot_layout.addLayout(h_opt)

        h_action = QHBoxLayout()
        self.btn_execute = QPushButton(t("pcd_plan.btn_execute"))
        self.btn_execute.setFont(QFont("Calibri", 11, QFont.Weight.Bold))
        self.btn_execute.setMinimumHeight(36)
        self.btn_execute.setStyleSheet(
            "background-color: #2E7D32; color: white; padding: 6px 18px; border-radius: 4px; font-weight: bold;"
        )
        self.btn_execute.clicked.connect(self._on_execute_clicked)

        self.btn_close = QPushButton(t("common.close"))
        self.btn_close.setMinimumHeight(36)
        self.btn_close.clicked.connect(self.reject)

        h_action.addWidget(self.btn_execute, stretch=1)
        h_action.addWidget(self.btn_close)
        bot_layout.addLayout(h_action)

        self.exec_progress = QProgressBar(self)
        self.exec_progress.setMaximumHeight(14)
        self.exec_progress.setTextVisible(True)
        self.exec_progress.hide()
        bot_layout.addWidget(self.exec_progress)

        layout.addWidget(self.bot_group)

    def retranslate_ui(self, _lang: str | None = None) -> None:
        self.setWindowTitle(t("pcd_plan.title"))
        self.top_group.setTitle(t("pcd_plan.group_info"))
        self.lbl_year.setText(t("pcd_plan.lbl_year"))
        self.lbl_month.setText(t("pcd_plan.lbl_month"))
        for idx in range(self.combo_month.count()):
            m = self.combo_month.itemData(idx)
            if m is not None:
                self.combo_month.setItemText(idx, t("pcd_plan.month_item", month=f"{int(m):02d}"))
        self.btn_auto_find.setText(t("pcd_plan.btn_auto_find"))
        self.lbl_file_type.setText(t(self._detected_file_type_key))
        self.lbl_plan_file.setText(t("pcd_plan.lbl_plan_file"))
        self.edit_plan_file.setPlaceholderText(t("pcd_plan.placeholder_plan_file"))
        self.btn_browse_plan.setText(t("pcd_plan.btn_browse_plan"))
        self.btn_auto_download.setText(t("pcd_plan.btn_auto_download"))
        self.btn_auto_download.setToolTip(t("pcd_plan.tooltip_auto_download"))
        self.btn_open_sharepoint.setText(t("pcd_plan.btn_open_sharepoint"))
        self.btn_open_sharepoint.setToolTip(t("pcd_plan.tooltip_open_sharepoint"))
        self.btn_scan.setText(t("pcd_plan.btn_scan"))
        self.lbl_hint.setText(t("pcd_plan.lbl_hint"))
        self.mid_group.setTitle(t("pcd_plan.group_results"))
        self.btn_select_all.setText(t("common.select_all"))
        self.btn_deselect_all.setText(t("common.deselect_all"))
        self.btn_reload_dict.setText(t("pcd_plan.btn_reload_dict"))
        self.btn_add_to_dict.setText(t("pcd_plan.btn_add_to_dict"))
        self.btn_add_to_dict.setToolTip(t("pcd_plan.tooltip_add_to_dict"))
        self.table.setHorizontalHeaderLabels([
            t("pcd_plan.col_select"),
            t("pcd_plan.col_material"),
            t("pcd_plan.col_machine_code"),
            t("pcd_plan.col_status"),
            t("pcd_plan.col_machine_name"),
            t("pcd_plan.col_phase"),
            t("pcd_plan.col_storage_path"),
        ])
        if self._scanned_items:
            self.lbl_stats.setText(t("pcd_plan.stats_found", count=len(self._scanned_items)))
            self._populate_table()
        else:
            self.lbl_stats.setText(t("pcd_plan.stats_empty"))
        self.bot_group.setTitle(t("pcd_plan.group_actions"))
        self.chk_send_email.setText(t("pcd_plan.chk_send_email"))
        self.chk_test_mode.setText(t("pcd_plan.chk_test_mode"))
        self.btn_execute.setText(t("pcd_plan.btn_execute"))
        self.btn_close.setText(t("common.close"))

    def _auto_detect_plan(self) -> None:
        """Attempt to locate the plan file automatically from OneDrive or local paths."""
        year = self.spin_year.value()
        month = self.combo_month.currentData()

        found = self.plan_service.find_monthly_plan_file(year=year, month=month)
        if found:
            p, ftype = found
            self.edit_plan_file.setText(str(p))
            if ftype == "end_of_period":
                self._detected_file_type_key = "pcd_plan.file_type_end"
                self.lbl_file_type.setText(t(self._detected_file_type_key))
                self.lbl_file_type.setStyleSheet("color: #2E7D32; font-weight: bold;")
            elif ftype == "beginning_of_period":
                self._detected_file_type_key = "pcd_plan.file_type_beginning"
                self.lbl_file_type.setText(t(self._detected_file_type_key))
                self.lbl_file_type.setStyleSheet("color: #0078D4; font-weight: bold;")
            else:
                self._detected_file_type_key = "pcd_plan.file_type_detected"
                self.lbl_file_type.setText(t(self._detected_file_type_key))
                self.lbl_file_type.setStyleSheet("color: #333; font-weight: bold;")
        else:
            self.edit_plan_file.clear()
            self._detected_file_type_key = "pcd_plan.file_type_not_found"
            self.lbl_file_type.setText(t(self._detected_file_type_key))
            self.lbl_file_type.setStyleSheet("color: #D32F2F;")

    def _browse_plan_file(self) -> None:
        start_dir = safe_dialog_start_dir(self.plan_service.base_dir)
        path, _ = QFileDialog.getOpenFileName(
            self,
            t("pcd_plan.file_dialog_title"),
            start_dir,
            t("common.file_filter_excel"),
        )
        if path:
            self.edit_plan_file.setText(path)
            self._save_pcd_base_dir_to_settings(Path(path))
            if "定期計画後明細計画" in path:
                self._detected_file_type_key = "pcd_plan.file_type_end"
                self.lbl_file_type.setText(t(self._detected_file_type_key))
                self.lbl_file_type.setStyleSheet("color: #2E7D32; font-weight: bold;")
            elif "月初明細計画" in path:
                self._detected_file_type_key = "pcd_plan.file_type_beginning"
                self.lbl_file_type.setText(t(self._detected_file_type_key))
                self.lbl_file_type.setStyleSheet("color: #0078D4; font-weight: bold;")
            else:
                self._detected_file_type_key = "pcd_plan.file_type_manual"
                self.lbl_file_type.setText(t(self._detected_file_type_key))
                self.lbl_file_type.setStyleSheet("color: #333; font-weight: bold;")

    def _save_pcd_base_dir_to_settings(self, file_path: Path) -> None:
        """Persist directory of selected plan file to settings.json so next scans find it automatically."""
        import json
        try:
            cfg_path = Path("config/settings.json")
            if not cfg_path.exists():
                cfg_path = Path("../config/settings.json")
            cfg: dict[str, Any] = {}
            if cfg_path.exists():
                with open(cfg_path, "r", encoding="utf-8") as f:
                    cfg = json.load(f)
            if "paths" not in cfg or not isinstance(cfg["paths"], dict):
                cfg["paths"] = {}
            parent_dir = str(file_path.parent)
            cfg["paths"]["pcd_base_dir"] = parent_dir
            cfg_path.parent.mkdir(parents=True, exist_ok=True)
            tmp = cfg_path.with_suffix(".tmp")
            with open(tmp, "w", encoding="utf-8") as f:
                json.dump(cfg, f, indent=2, ensure_ascii=False)
            tmp.replace(cfg_path)
            logger.info("Saved custom pcd_base_dir to %s: %s", cfg_path, parent_dir)
        except Exception as e:
            logger.debug("Could not save pcd_base_dir to settings: %s", e)

    def _on_auto_download_clicked(self) -> None:
        """Trigger background browser automation to download plan from SharePoint."""
        year = self.spin_year.value()
        month = self.combo_month.currentData()

        self.btn_auto_download.setEnabled(False)
        self.btn_scan.setEnabled(False)
        self.btn_browse_plan.setEnabled(False)
        self.pbar_download.setVisible(True)
        self.lbl_download_status.setText(
            t("pcd_plan.status_connecting_sp", month=f"{int(month):02d}", year=year)
        )
        self.lbl_download_status.setStyleSheet("color: #0F6CBD; font-weight: bold;")

        self._download_worker = PCDSharePointDownloadWorker(year=year, month=month, parent=self)
        self._download_worker.progress.connect(self._on_download_progress)
        self._download_worker.finished.connect(self._on_download_finished)
        self._download_worker.error.connect(self._on_download_error)
        self._download_worker.start()

    def _on_download_progress(self, msg: str) -> None:
        """Update status label with current download step."""
        clean_msg = msg.replace("[*]", "").replace("[+]", "").strip()
        self.lbl_download_status.setText(clean_msg)

    def _on_download_finished(self, file_path: Path) -> None:
        """Handle successful SharePoint download: populate input, save dir, and scan."""
        self.pbar_download.setVisible(False)
        self.btn_auto_download.setEnabled(True)
        self.btn_scan.setEnabled(True)
        self.btn_browse_plan.setEnabled(True)
        self.lbl_download_status.setText(t("pcd_plan.status_downloaded", name=file_path.name))
        self.lbl_download_status.setStyleSheet("color: #2E7D32; font-weight: bold;")

        self.edit_plan_file.setText(str(file_path))
        self._save_pcd_base_dir_to_settings(file_path)
        # Automatically trigger scanning the downloaded plan file!
        self._on_scan_clicked()

    def _on_download_error(self, err_msg: str) -> None:
        """Handle download failure with actionable notice."""
        self.pbar_download.setVisible(False)
        self.btn_auto_download.setEnabled(True)
        self.btn_scan.setEnabled(True)
        self.btn_browse_plan.setEnabled(True)
        self.lbl_download_status.setText(t("pcd_plan.status_download_failed"))
        self.lbl_download_status.setStyleSheet("color: #D32F2F; font-weight: bold;")
        QMessageBox.warning(
            self,
            t("msg.error.sp_download_title"),
            t("msg.error.sp_download_body", error=sanitize_error_for_user(err_msg)),
        )

    def _on_open_sharepoint_clicked(self) -> None:
        """Open official PCD SharePoint library in default web browser."""
        from src.services.pcd_plan_service import open_pcd_sharepoint_url, OFFICIAL_PCD_SHAREPOINT_URL
        success = open_pcd_sharepoint_url()
        if not success:
            QMessageBox.warning(
                self,
                t("msg.error.open_browser_title"),
                t("msg.error.open_browser_body", url=OFFICIAL_PCD_SHAREPOINT_URL),
            )

    def _on_scan_clicked(self) -> None:
        file_path = self.edit_plan_file.text().strip()
        if not file_path or not Path(file_path).exists():
            QMessageBox.warning(self, t("common.error"), t("pcd_plan.msg_invalid_plan_file"))
            return

        try:
            self.dict_service.load()
            result = self.plan_service.parse_plan_file(file_path)
            self._scanned_items = result.items
            self._populate_table()
            if self._scanned_items:
                self.lbl_stats.setText(t("pcd_plan.stats_found", count=len(self._scanned_items)))
            else:
                self.lbl_stats.setText(t("pcd_plan.stats_none_found"))
                QMessageBox.information(
                    self,
                    t("pcd_plan.msg_scan_result_title"),
                    t("pcd_plan.msg_scan_result_empty", total_rows=result.total_rows_scanned),
                )
        except Exception as exc:
            logger.error("Error scanning plan file: %s", exc)
            self._handle_scan_error(file_path, exc)

    def _handle_scan_error(self, file_path: str, exc: Exception) -> None:
        p = Path(file_path)
        from src.services.pcd_plan_service import is_cloud_placeholder, is_onedrive_running, start_onedrive

        if is_cloud_placeholder(p) and not is_onedrive_running():
            reply = QMessageBox.question(
                self,
                t("msg.confirm.onedrive_placeholder_title"),
                t("msg.confirm.onedrive_placeholder_body", name=p.name),
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
                QMessageBox.StandardButton.Yes,
            )
            if reply == QMessageBox.StandardButton.Yes:
                started = start_onedrive()
                if started:
                    QMessageBox.information(
                        self,
                        t("pcd_plan.msg_onedrive_started_title"),
                        t("pcd_plan.msg_onedrive_started_body"),
                    )
                else:
                    QMessageBox.warning(
                        self,
                        t("msg.error.onedrive_open_title"),
                        t("msg.error.onedrive_open_body"),
                    )
            return

        QMessageBox.critical(
            self,
            t("msg.error.scan_plan_title"),
            t("msg.error.scan_plan_body", name=p.name, error=sanitize_error_for_user(exc)),
        )

    def _populate_table(self) -> None:
        self.table.setRowCount(0)
        year = self.spin_year.value()
        month = self.combo_month.currentData()
        year_month_str = f"{year}.{month:02d}"

        self.table.setRowCount(len(self._scanned_items))

        for row_idx, item in enumerate(self._scanned_items):
            # Col 0: Checkbox
            chk = QCheckBox()
            chk.setChecked(True)
            chk_widget = QWidget()
            chk_layout = QHBoxLayout(chk_widget)
            chk_layout.setContentsMargins(0, 0, 0, 0)
            chk_layout.setAlignment(Qt.AlignmentFlag.AlignCenter)
            chk_layout.addWidget(chk)
            self.table.setCellWidget(row_idx, 0, chk_widget)

            # Col 1: Material Code
            item_mat = QTableWidgetItem(item.material_code)
            item_mat.setFont(QFont("Calibri", 10, QFont.Weight.Bold))
            self.table.setItem(row_idx, 1, item_mat)

            # Col 2: Machine Code (4 chars)
            item_code = QTableWidgetItem(item.machine_code_4char)
            self.table.setItem(row_idx, 2, item_code)

            # Col 3: Status
            is_dark = get_theme_manager().is_dark()
            item_st = QTableWidgetItem(item.history_status)
            item_st.setForeground(QColor("#34D399" if is_dark else "#2E7D32"))
            self.table.setItem(row_idx, 3, item_st)

            # Col 4: Machine Name / Model
            model_name = item.machine_name or t("pcd_plan.undefined_model")
            item_model = QTableWidgetItem(model_name)
            if not item.machine_name:
                item_model.setForeground(QColor("#F87171" if is_dark else "#C62828"))
                item_model.setFont(QFont("Calibri", 10, QFont.Weight.Bold))
            self.table.setItem(row_idx, 4, item_model)

            # Col 5: Phase selector (Combo)
            phase_combo = QComboBox()
            if item.is_trial:
                phase_combo.addItems(["DMT", "PMT", "PP", "MP"])
                phase_combo.setCurrentText("DMT")
            else:
                phase_combo.addItems(["MP", "PP", "DMT", "PMT"])
                phase_combo.setCurrentText("MP")
            self.table.setCellWidget(row_idx, 5, phase_combo)

            # Col 6: Expected Storage Path
            clean_model = item.machine_name or "Unknown_Model"
            phase_str = phase_combo.currentText()
            expected_path = f"{DEFAULT_BOM_STORAGE_ROOT}\\{clean_model}\\{phase_str}\\{year_month_str}\\{item.material_code}"
            item_path = QTableWidgetItem(expected_path)
            item_path.setToolTip(expected_path)
            self.table.setItem(row_idx, 6, item_path)

            # Update path on phase change
            phase_combo.currentTextChanged.connect(
                lambda val, r=row_idx, m=clean_model, ym=year_month_str, mat=item.material_code: self._update_row_path(r, m, val, ym, mat)
            )
        auto_fit_table_columns(self.table)

    def _update_row_path(self, row: int, model: str, phase: str, ym: str, mat: str) -> None:
        expected_path = f"{DEFAULT_BOM_STORAGE_ROOT}\\{model}\\{phase}\\{ym}\\{mat}"
        item_path = self.table.item(row, 6)
        if item_path:
            item_path.setText(expected_path)
            item_path.setToolTip(expected_path)

    def _set_all_rows_checked(self, checked: bool) -> None:
        for r in range(self.table.rowCount()):
            w = self.table.cellWidget(r, 0)
            if w:
                chk = w.findChild(QCheckBox)
                if chk:
                    chk.setChecked(checked)

    def _reload_dictionary(self) -> None:
        success, msg = self.dict_service.reload_from_excel()
        if success:
            QMessageBox.information(self, t("common.info"), msg)
            # Re-match items
            for item in self._scanned_items:
                matched = self.dict_service.extract_and_lookup_material(item.material_code)
                item.machine_info = matched
                item.machine_name = matched.machine_name if matched else ""
            self._populate_table()
        else:
            QMessageBox.warning(self, t("common.error"), msg)

    def _open_add_to_dict_dialog(self) -> None:
        """Dialog to add a new machine code and write back 2-way to file_loaimay_nhommail.xlsx."""
        selected_rows = self.table.selectionModel().selectedRows()
        default_code = ""
        if selected_rows:
            r = selected_rows[0].row()
            default_code = self.table.item(r, 2).text() if self.table.item(r, 2) else ""

        dlg = QDialog(self)
        dlg.setWindowTitle(t("pcd_plan.add_dict.title"))
        dlg.resize(450, 220)
        d_layout = QVBoxLayout(dlg)

        f_layout = QHBoxLayout()
        f_layout.addWidget(QLabel(t("pcd_plan.add_dict.lbl_code")))
        edit_code = QLineEdit(default_code)
        f_layout.addWidget(edit_code)
        d_layout.addLayout(f_layout)

        f_model = QHBoxLayout()
        f_model.addWidget(QLabel(t("pcd_plan.add_dict.lbl_model")))
        combo_model = QComboBox()
        combo_model.setEditable(True)
        # Populate existing models
        known_models = sorted(list({m.machine_name for m in self.dict_service.get_all_machines() if m.machine_name}))
        combo_model.addItems(known_models)
        f_model.addWidget(combo_model)
        d_layout.addLayout(f_model)

        f_var = QHBoxLayout()
        f_var.addWidget(QLabel(t("pcd_plan.add_dict.lbl_variant")))
        edit_var = QLineEdit()
        f_var.addWidget(edit_var)
        d_layout.addLayout(f_var)

        btn_box = QHBoxLayout()
        btn_save = QPushButton(t("pcd_plan.add_dict.btn_save"))
        btn_save.setStyleSheet("background-color: #0078D4; color: white; font-weight: bold; padding: 6px;")
        btn_cancel = QPushButton(t("common.cancel"))
        btn_cancel.clicked.connect(dlg.reject)

        def _do_save():
            c = edit_code.text().strip().upper()
            m = combo_model.currentText().strip()
            v = edit_var.text().strip()
            if not c or not m:
                QMessageBox.warning(dlg, t("msg.error.missing_info_title"), t("pcd_plan.add_dict.msg_missing_fields"))
                return
            success = self.dict_service.add_or_update_machine_code(machine_name=m, new_code=c, variant=v)
            if success:
                QMessageBox.information(
                    dlg,
                    t("common.success"),
                    t("pcd_plan.add_dict.msg_saved", code=c, model=m),
                )
                dlg.accept()
                self._reload_dictionary()
            else:
                QMessageBox.critical(dlg, t("common.error"), t("pcd_plan.add_dict.msg_save_failed"))

        btn_save.clicked.connect(_do_save)
        btn_box.addWidget(btn_save)
        btn_box.addWidget(btn_cancel)
        d_layout.addLayout(btn_box)
        try:
            dlg.exec()
        finally:
            dlg.deleteLater()

    def _on_execute_clicked(self) -> None:
        """Execute folder creation and member package distribution for selected items."""
        selected_indices = []
        for r in range(self.table.rowCount()):
            w = self.table.cellWidget(r, 0)
            if w:
                chk = w.findChild(QCheckBox)
                if chk and chk.isChecked():
                    selected_indices.append(r)

        if not selected_indices:
            QMessageBox.warning(self, t("msg.error.not_selected_title"), t("pcd_plan.msg_select_at_least_one"))
            return

        if self._create_worker is not None and self._create_worker.isRunning():
            return

        # Prepare jobs on UI thread (prompt confirmations & read DB/i18n safely before entering worker thread)
        template_path = Path(DEFAULT_MEMBER_TEMPLATE)
        jobs: list[dict[str, Any]] = []
        pre_errors: list[tuple[Path, Exception]] = []
        skipped_count = 0
        now_str = datetime.datetime.now().strftime("%d/%m")
        selected_email_rows: list[tuple[str, str, Path]] = []

        for r in selected_indices:
            mat_item = self.table.item(r, 1)
            mat_code = mat_item.text().strip() if mat_item else ""
            model_item = self.table.item(r, 4)
            model_name = model_item.text().strip() if model_item else "Unknown_Model"
            phase_combo = self.table.cellWidget(r, 5)
            phase = phase_combo.currentText().strip() if isinstance(phase_combo, QComboBox) else "MP"
            path_item = self.table.item(r, 6)
            folder_str = path_item.text().strip() if path_item else ""

            if not folder_str:
                continue

            if is_unc_path(folder_str):
                resolved_folder = resolve_accessible_unc_path(folder_str, timeout=0.5)
                if not resolved_folder:
                    # Never fall through to raw Path.exists()/mkdir() on an unreachable/incomplete UNC path.
                    pre_errors.append((Path(folder_str), OSError(f"UNC path unreachable: {folder_str}")))
                    continue
                target_folder = Path(resolved_folder)
            else:
                target_folder = Path(folder_str)

            # Check if directory already exists
            exists_now = False
            try:
                exists_now = target_folder.exists()
            except OSError:
                exists_now = False
            if exists_now:
                reply = QMessageBox.question(
                    self,
                    t("msg.confirm.folder_exists_title"),
                    t("msg.confirm.folder_exists_body", path=target_folder),
                    QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
                    QMessageBox.StandardButton.No,
                )
                if reply != QMessageBox.StandardButton.Yes:
                    skipped_count += 1
                    continue

            matched_members = self.db_manager.get_members_for_machine(model_name)
            if matched_members:
                engineers = [m.account_id for m in matched_members]
            else:
                active_members = self.db_manager.get_members(active_only=True)
                engineers = [m.account_id for m in active_members[:4]] if active_members else [
                    "Toan_mecha",
                    "Hung_mecha1",
                    "Huong_mecha2",
                    "Dien_electrical",
                ]

            jobs.append({
                "mat_code": mat_code,
                "model_name": model_name,
                "phase": phase,
                "target_folder": target_folder,
                "engineers": engineers,
                "a1_text": t("pcd_plan.excel_machine_code", code=mat_code),
                "f1_texts": {eng: t("pcd_plan.excel_in_charge", name=eng) for eng in engineers},
            })
            selected_email_rows.append((model_name, phase, target_folder))

        self._pending_exec_meta = {
            "skipped_count": skipped_count,
            "now_str": now_str,
            "email_rows": selected_email_rows,
            "pre_errors": pre_errors,
            "done": False,
        }

        if not jobs:
            self._on_folder_create_finished([], [])
            return

        self.btn_execute.setEnabled(False)
        self.btn_close.setEnabled(False)
        self.exec_progress.setRange(0, len(jobs))
        self.exec_progress.setValue(0)
        self.exec_progress.show()
        if not self._has_wait_cursor:
            QApplication.setOverrideCursor(Qt.CursorShape.WaitCursor)
            self._has_wait_cursor = True

        worker = PCDFolderCreateWorker(jobs=jobs, template_path=template_path, parent=self)
        self._create_worker = worker
        worker.progress.connect(self._on_folder_create_progress)
        worker.completed.connect(self._on_folder_create_finished)
        worker.finished.connect(worker.deleteLater)
        worker.start()

        # Keep headless pytest callers deterministic while still exercising the real QThread worker
        if os.environ.get("PYTEST_CURRENT_TEST"):
            app = QApplication.instance()
            deadline = time.monotonic() + 30.0
            while not self._pending_exec_meta.get("done") and time.monotonic() < deadline:
                if app is not None:
                    app.processEvents()
                try:
                    if worker.isRunning():
                        worker.wait(20)
                except RuntimeError:
                    break
            if app is not None:
                app.processEvents()

    def _on_folder_create_progress(self, current: int, total: int) -> None:
        self.exec_progress.setRange(0, max(1, total))
        self.exec_progress.setValue(current)

    def _on_folder_create_finished(
        self,
        created_folders: list[Path],
        errors: list[tuple[Path, Exception]],
    ) -> None:
        meta = self._pending_exec_meta
        meta["done"] = True
        self._restore_wait_cursor()
        self.exec_progress.hide()
        self.btn_execute.setEnabled(True)
        self.btn_close.setEnabled(True)
        if self._create_worker is not None:
            try:
                if self._create_worker.isRunning():
                    self._create_worker.wait(2000)
            except RuntimeError:
                pass
            self._create_worker = None

        all_errors = list(meta.get("pre_errors") or []) + list(errors)
        for target_folder, exc in all_errors:
            QMessageBox.critical(
                self,
                t("msg.error.create_folder_title"),
                t("msg.error.create_folder_body", path=target_folder, error=sanitize_error_for_user(exc)),
            )

        skipped_count = int(meta.get("skipped_count", 0))
        now_str = str(meta.get("now_str") or datetime.datetime.now().strftime("%d/%m"))
        email_rows: list[tuple[str, str, Path]] = list(meta.get("email_rows") or [])

        msg = t("pcd_plan.msg_created_folders", count=len(created_folders))
        if skipped_count > 0:
            msg += "\n" + t("pcd_plan.msg_skipped_folders", count=skipped_count)
        QMessageBox.information(self, t("pcd_plan.msg_create_done_title"), msg)

        # Prompt to send Email if checked - strictly separated by Model!
        if self.chk_send_email.isChecked() and created_folders:
            self.mailer.test_mode = self.chk_test_mode.isChecked()

            from collections import defaultdict
            model_groups: dict[str, list[tuple[str, Path]]] = defaultdict(list)
            created_set = set(created_folders)
            for mod_name, phase_str, p in email_rows:
                if p in created_set:
                    model_groups[mod_name].append((phase_str, p))

            from src.gui.leader_view import EmailPreviewDialog
            total_groups = len(model_groups)
            for idx, (mod_name, row_list) in enumerate(model_groups.items(), start=1):
                qty = len(row_list)
                first_phase, first_folder = row_list[0]
                # The attachment path should be the model's base folder (parent of the machine code folder)
                att_dir = first_folder.parent if first_folder.parent and first_folder.parent != first_folder else first_folder

                preview = self.mailer.build_task_assignment_email(
                    machine_type=mod_name,
                    start_date=now_str,
                    quantity=qty,
                    phase=first_phase,
                    deadline_copy=(datetime.datetime.now() + datetime.timedelta(days=3)).strftime("%d.%m.%Y"),
                    deadline_verify=(datetime.datetime.now() + datetime.timedelta(days=5)).strftime("%d.%m.%Y"),
                    attachment_path=att_dir,
                )
                dlg = EmailPreviewDialog(preview=preview, mailer=self.mailer, parent=self)
                dlg.setWindowTitle(
                    t("pcd_plan.email_preview_title", idx=idx, total=total_groups, model=mod_name, qty=qty)
                )
                try:
                    dlg.exec()
                finally:
                    dlg.deleteLater()

        self.projects_created.emit(created_folders)
        self.accept()
