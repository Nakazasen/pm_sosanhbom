"""Main PyQt6 Desktop GUI Application for Kyocera SSBOM Automation.

Provides:
- Main QMainWindow container with tabbed/role-based navigation between:
  * Leader Management Workspace (LeaderView)
  * Member Input Workspace (MemberView)
- Status bar with connection indicators and environment status.
- Real-time logging console dock capturing system events.
- Menu bar, toolbar, language switcher, settings dialog launcher, and non-tech error dialogs.
"""

from __future__ import annotations

import logging
import os
import sys
from pathlib import Path
from typing import Any, Optional

from PyQt6.QtCore import QObject, QSettings, QSize, QThread, Qt, QTimer, QUrl, pyqtSignal, pyqtSlot
from PyQt6.QtGui import QAction, QDesktopServices, QFont, QIcon
from PyQt6.QtWidgets import (
    QApplication,
    QComboBox,
    QDialog,
    QDockWidget,
    QLabel,
    QMainWindow,
    QMessageBox,
    QPlainTextEdit,
    QPushButton,
    QStatusBar,
    QTabWidget,
    QToolBar,
    QVBoxLayout,
    QWidget,
)

from src.core.path_utils import (
    get_app_base_dir,
    get_asset_path,
    is_incomplete_unc_path,
    normalize_cross_factory_unc_path,
    safe_exists,
    safe_is_dir,
    safe_is_file,
)
from src.gui.async_scan import finish_background_jobs
from src.gui.guide_panel import AVATAR_FILE, GuidePanel
from src.gui.leader_view import LeaderWorkspaceView
from src.gui.member_view import MemberWorkspaceView
from src.gui.styles import (
    compute_smart_geometry,
    ensure_window_fits_screen,
    get_theme_manager,
)
from src.gui.update_dialog import UpdateDialog
from src.services.app_updates import AppUpdateManager, get_build_release_notes, get_build_version
from src.services.update_delivery import UpdateDeliveryService
from src.ui.i18n import (
    SUPPORTED_LANGUAGES,
    get_i18n,
    load_language_preference,
    sanitize_error_for_user,
    save_language_preference,
    t,
)

logger = logging.getLogger(__name__)

_global_terminating_threads: list[QThread] = []


class LogEmitter(QObject):
    """QObject wrapper emitting string signals safely across threads."""

    new_record = pyqtSignal(str)


class QLogHandler(logging.Handler):
    """Custom logging handler emitting formatted messages to PyQt widgets safely."""

    def __init__(self) -> None:
        super().__init__()
        self.emitter = LogEmitter()
        self.setFormatter(logging.Formatter("[%(asctime)s] [%(levelname)s] %(message)s", datefmt="%H:%M:%S"))

    @property
    def new_record(self) -> Any:
        return self.emitter.new_record

    def emit(self, record: logging.LogRecord) -> None:
        try:
            msg = self.format(record)
            self.emitter.new_record.emit(msg)
        except Exception:
            pass


class SilentUpdateCheckWorker(QThread):
    """Background QThread performing non-blocking update discovery across LAN sources."""

    candidate_found = pyqtSignal(object, str, object, object)

    def __init__(self, base_dir: Path, parent: QObject | None = None) -> None:
        super().__init__(parent)
        self.base_dir = base_dir

    def run(self) -> None:
        try:
            update_mgr = AppUpdateManager(install_root=self.base_dir)
            current_ver = update_mgr.get_active_version()
            build_ver = get_build_version()
            if build_ver and build_ver != "unknown":
                current_ver = build_ver

            logger.info("Silent update check: running version v%s...", current_ver)
            delivery_worker = UpdateDeliveryService(base_dir=self.base_dir, current_version=current_ver)
            cfg = delivery_worker.load_sources_configuration()
            if not cfg.get("startup_check", True):
                logger.info("Automatic startup update check is disabled in config.")
                return

            candidate = delivery_worker.check_for_updates()
            if candidate:
                logger.info(
                    "Found new update v%s (package %s). Preparing update prompt.",
                    candidate.version,
                    candidate.package_name,
                )
                self.candidate_found.emit(candidate, current_ver, delivery_worker, update_mgr)
            else:
                logger.info("Silent update check: system is on latest version (v%s).", current_ver)
        except Exception as exc:
            logger.warning("Silent background update check failed: %s", exc)


class SSBOMMainWindow(QMainWindow):
    """Main application window for Kyocera automated BOM comparison."""

    def closeEvent(self, event: Any) -> None:
        """Ensure logging handler is detached cleanly and background workers stopped on window close."""
        timer = getattr(self, "_periodic_update_timer", None)
        if timer is not None:
            try:
                timer.stop()
            except Exception:
                pass

        worker = getattr(self, "_update_check_worker", None)
        self._update_check_worker = None
        if worker is not None:
            try:
                worker.candidate_found.disconnect()
            except Exception:
                pass
            is_running = False
            try:
                is_running = worker.isRunning()
            except Exception:
                is_running = False

            if is_running:
                try:
                    worker.quit()
                    worker.wait(1000)
                except Exception:
                    pass
                try:
                    if worker.isRunning():
                        _global_terminating_threads.append(worker)
                        worker.finished.connect(
                            lambda w=worker: _global_terminating_threads.remove(w)
                            if w in _global_terminating_threads
                            else None
                        )
                except Exception:
                    pass

        if hasattr(self, "guide_panel"):
            if "pytest" not in sys.modules:
                self._guide_settings().setValue("guide/open", not self.guide_panel.isHidden())
            self.guide_panel.release()
        if hasattr(self, "leader_view") and self.leader_view is not None:
            try:
                self.leader_view.close()
            except Exception:
                pass
        if hasattr(self, "theme_mgr") and self.theme_mgr is not None:
            try:
                self.theme_mgr.theme_changed.disconnect(self._on_theme_changed)
            except Exception:
                pass
        try:
            get_i18n().unsubscribe(self.retranslate_ui)
        except Exception:
            pass
        if hasattr(self, "log_handler") and self.log_handler in logging.getLogger().handlers:
            logging.getLogger().removeHandler(self.log_handler)
        super().closeEvent(event)

    def __init__(
        self,
        base_dir: Path | None = None,
        config_path: Path | None = None,
    ) -> None:
        super().__init__()
        self._explicit_base_dir = base_dir is not None
        self.base_dir = Path(base_dir) if base_dir else get_app_base_dir()
        self.config_path = Path(config_path) if config_path is not None else None
        self._update_check_worker: SilentUpdateCheckWorker | None = None
        self._active_update_dialog: UpdateDialog | None = None
        self._periodic_update_timer: QTimer | None = None

        # Load saved language preference when config_path is provided or in normal runtime
        if self.config_path is not None or "pytest" not in sys.modules:
            saved_lang = load_language_preference(self.config_path)
            get_i18n().set_language(saved_lang)

        # Initialize global crash protection and diagnostic logging
        from src.core.crash_handler import setup_crash_protection
        setup_crash_protection(base_dir=self.base_dir)

        self.setWindowTitle(t("app.window_title"))
        self.theme_mgr = get_theme_manager()
        self.theme_mgr.apply_theme_to_app()
        app_icon_path = get_asset_path("icon.png", self.base_dir)
        if app_icon_path:
            from PyQt6.QtGui import QIcon
            self.setWindowIcon(QIcon(str(app_icon_path)))
        else:
            self.setWindowIcon(self.theme_mgr.get_styled_icon("layers"))

        self._init_ui()
        self._setup_logging_dock()
        self._setup_menus_and_toolbars()
        self._setup_guide_panel()
        self._setup_status_bar()

        x, y, w, h, is_compact = compute_smart_geometry(
            widget_or_parent=self,
            ideal_w=1280,
            ideal_h=800,
            min_w=880,
            min_h=480,
            max_w_ratio=0.96,
            max_h_ratio=0.92,
            margin_bottom=20,
        )
        self.setMinimumSize(min(880, w), min(480, h))
        self.setGeometry(x, y, w, h)
        # Open for newcomers; stays closed once the user closed it, or when the window is too narrow for the tables
        if "pytest" not in sys.modules and w >= 1100 and self._guide_settings().value("guide/open", True, type=bool):
            self.guide_panel.show()
        get_i18n().subscribe(self.retranslate_ui)

        # Schedule background update check if enabled in sources config (skipped during unit testing)
        if "pytest" not in sys.modules:
            self._attach_update_log()
            QTimer.singleShot(1500, self._show_whats_new_once)
            QTimer.singleShot(2500, self._check_updates_silent)
            QTimer.singleShot(8000, self._prune_old_updates_background)

            # Periodic background update check every 60 minutes
            self._periodic_update_timer = QTimer(self)
            self._periodic_update_timer.setInterval(60 * 60 * 1000)
            self._periodic_update_timer.timeout.connect(self._check_updates_silent)
            self._periodic_update_timer.start()

        logger.info("SSBOM system initialized successfully.")

    def showEvent(self, event: Any) -> None:
        """Ensure main window never clips beneath the Windows taskbar on initial show."""
        super().showEvent(event)
        ensure_window_fits_screen(self, margin_bottom=20)

    def _init_ui(self) -> None:
        """Create central tab widget hosting Leader and Member views."""
        central_widget = QWidget()
        self.setCentralWidget(central_widget)
        main_layout = QVBoxLayout(central_widget)
        main_layout.setContentsMargins(8, 8, 8, 8)

        # Tab Widget for Role-based Navigation
        self.tabs = QTabWidget()
        self.tabs.setFont(QFont("Calibri", 10, QFont.Weight.Bold))

        # View 1: Leader Workspace
        self.leader_view = LeaderWorkspaceView(
            parent=self,
            base_dir=self.base_dir if self._explicit_base_dir else None,
            config_path=self.config_path,
            app_install_dir=self.base_dir,
        )
        self.tabs.addTab(self.leader_view, self.theme_mgr.get_styled_icon("users"), t("app.tab.leader"))

        # View 2: Member Workspace
        self.member_view = MemberWorkspaceView(parent=self, base_dir=self.base_dir)
        self.tabs.addTab(self.member_view, self.theme_mgr.get_styled_icon("user-check"), t("app.tab.member"))

        # Ensure Leader Workspace is active by default
        self.tabs.setCurrentIndex(0)

        main_layout.addWidget(self.tabs)

        # Wire cross-view events
        self.member_view.submission_completed.connect(self._on_member_submitted)
        self.leader_view.batch_finished.connect(self._on_batch_finished)

    def _setup_menus_and_toolbars(self) -> None:
        """Construct top MenuBar and Quick ToolBar with SVG icons."""
        menu_bar = self.menuBar()

        # Menu: Hệ thống (File)
        self.file_menu = menu_bar.addMenu(t("app.menu.system"))

        # Action: Tải BOM từ Teamcenter PLM / SAP R3
        self.action_download_plm = QAction(t("app.action.download_plm"), self)
        self.action_download_plm.setIcon(self.theme_mgr.get_styled_icon("download"))
        self.action_download_plm.setShortcut("Ctrl+D")
        self.action_download_plm.setToolTip(t("app.action.download_plm_tooltip"))
        self.action_download_plm.triggered.connect(self.leader_view._open_plm_download_dialog)
        self.file_menu.addAction(self.action_download_plm)

        self.action_settings = QAction(t("app.action.settings"), self)
        self.action_settings.setIcon(self.theme_mgr.get_styled_icon("settings"))
        self.action_settings.setShortcut("Ctrl+,")
        self.action_settings.setToolTip(t("app.action.settings_tooltip"))
        self.action_settings.triggered.connect(self.open_settings_dialog)
        self.file_menu.addAction(self.action_settings)

        self.action_bom_filter = QAction(t("app.action.bom_filter"), self)
        self.action_bom_filter.setIcon(self.theme_mgr.get_styled_icon("filter"))
        self.action_bom_filter.setShortcut("Ctrl+B")
        self.action_bom_filter.setToolTip(t("app.action.bom_filter_tooltip"))
        self.action_bom_filter.triggered.connect(self.open_bom_filter_dialog)
        self.file_menu.addAction(self.action_bom_filter)

        self.action_standalone_filter = QAction(t("app.action.standalone_filter"), self)
        self.action_standalone_filter.setIcon(self.theme_mgr.get_styled_icon("filter"))
        self.action_standalone_filter.setShortcut("Ctrl+Shift+B")
        self.action_standalone_filter.setToolTip(t("app.action.standalone_filter_tooltip"))
        self.action_standalone_filter.triggered.connect(self.open_standalone_bom_filter_dialog)
        self.file_menu.addAction(self.action_standalone_filter)

        self.action_bom_update = QAction(t("app.action.bom_update"), self)
        self.action_bom_update.setIcon(self.theme_mgr.get_styled_icon("refresh"))
        self.action_bom_update.setShortcut("Ctrl+U")
        self.action_bom_update.setToolTip(t("app.action.bom_update_tooltip"))
        self.action_bom_update.triggered.connect(lambda: self.open_bom_update_dialog())
        self.file_menu.addAction(self.action_bom_update)

        self.action_quick_view_cttt = QAction(t("app.action.quick_view_cttt"), self)
        self.action_quick_view_cttt.setIcon(self.theme_mgr.get_styled_icon("search"))
        self.action_quick_view_cttt.setShortcut("Ctrl+Shift+V")
        self.action_quick_view_cttt.setToolTip(t("app.action.quick_view_cttt_tooltip"))
        self.action_quick_view_cttt.triggered.connect(lambda: self.open_cttt_total_quick_view_dialog())
        self.file_menu.addAction(self.action_quick_view_cttt)

        self.action_rev_list_compare = QAction(t("app.action.rev_list_compare"), self)
        self.action_rev_list_compare.setIcon(self.theme_mgr.get_styled_icon("check-circle"))
        self.action_rev_list_compare.setShortcut("Ctrl+Shift+R")
        self.action_rev_list_compare.setToolTip(t("app.action.rev_list_compare_tooltip"))
        self.action_rev_list_compare.triggered.connect(lambda: self.open_rev_list_compare_dialog())
        self.file_menu.addAction(self.action_rev_list_compare)

        self.action_theme = QAction(t("app.action.toggle_theme"), self)
        self.action_theme.setShortcut("Ctrl+T")
        self.action_theme.triggered.connect(self._toggle_theme)
        self._update_theme_action(self.theme_mgr.current_theme)
        self.file_menu.addAction(self.action_theme)

        self.action_toggle_log = QAction(t("app.action.toggle_log"), self)
        self.action_toggle_log.setIcon(self.theme_mgr.get_styled_icon("clipboard"))
        self.action_toggle_log.setShortcut("Ctrl+L")
        self.action_toggle_log.setCheckable(True)
        self.action_toggle_log.setChecked(False)
        self.action_toggle_log.setToolTip(t("app.action.toggle_log_tooltip"))
        self.action_toggle_log.triggered.connect(self._toggle_logging_dock)
        self.log_dock.visibilityChanged.connect(self._on_log_dock_visibility_changed)
        self.file_menu.addAction(self.action_toggle_log)

        self.file_menu.addSeparator()
        self.action_exit = QAction(t("app.action.exit"), self)
        self.action_exit.setShortcut("Alt+F4")
        self.action_exit.triggered.connect(self.close)
        self.file_menu.addAction(self.action_exit)

        # Menu: Không gian làm việc (Workspaces)
        self.mode_menu = menu_bar.addMenu(t("app.menu.workspace"))
        self.action_goto_leader = QAction(t("app.action.goto_leader"), self)
        self.action_goto_leader.setIcon(self.theme_mgr.get_styled_icon("users"))
        self.action_goto_leader.triggered.connect(lambda: self.switch_view(0))
        self.mode_menu.addAction(self.action_goto_leader)

        self.action_goto_member = QAction(t("app.action.goto_member"), self)
        self.action_goto_member.setIcon(self.theme_mgr.get_styled_icon("user-check"))
        self.action_goto_member.triggered.connect(lambda: self.switch_view(1))
        self.mode_menu.addAction(self.action_goto_member)

        # Menu: Ngôn ngữ (Language)
        self.lang_menu = menu_bar.addMenu(t("app.menu.language"))
        self.lang_actions: dict[str, QAction] = {}
        for code, name in SUPPORTED_LANGUAGES.items():
            act = QAction(f"{name} ({code.upper()})", self)
            act.setCheckable(True)
            act.setChecked(code == get_i18n().current_language)
            act.triggered.connect(lambda _checked=False, c=code: self.change_language(c))
            self.lang_menu.addAction(act)
            self.lang_actions[code] = act

        # Menu: Help
        self.help_menu = menu_bar.addMenu(t("app.menu.help"))
        self.action_user_guide = QAction(t("app.action.user_guide"), self)
        self.action_user_guide.setIcon(self.theme_mgr.get_styled_icon("info"))
        self.action_user_guide.setShortcut("F1")
        self.action_user_guide.setToolTip(t("app.action.user_guide_tooltip"))
        self.action_user_guide.triggered.connect(self._open_user_guide)
        self.help_menu.addAction(self.action_user_guide)
        self.help_menu.addSeparator()

        self.action_check_updates = QAction(t("app.action.check_updates"), self)
        self.action_check_updates.setIcon(self.theme_mgr.get_styled_icon("refresh"))
        self.action_check_updates.triggered.connect(lambda: self.check_for_updates(interactive=True))
        self.help_menu.addAction(self.action_check_updates)

        self.action_open_logs = QAction(t("app.action.open_logs"), self)
        self.action_open_logs.setIcon(self.theme_mgr.get_styled_icon("folder"))
        self.action_open_logs.setToolTip(t("app.action.open_logs_tooltip"))
        self.action_open_logs.triggered.connect(self._open_logs_folder)
        self.help_menu.addAction(self.action_open_logs)

        self.action_send_error_log = QAction(self._get_send_error_log_label(), self)
        self.action_send_error_log.setIcon(self.theme_mgr.get_styled_icon("clipboard"))
        self.action_send_error_log.triggered.connect(self._send_diagnostic_log_to_lan)
        self.help_menu.addAction(self.action_send_error_log)

        self.help_menu.addSeparator()
        self.action_about = QAction(t("app.action.about"), self)
        self.action_about.setIcon(self.theme_mgr.get_styled_icon("info"))
        self.action_about.triggered.connect(self._show_about_dialog)
        self.help_menu.addAction(self.action_about)

        # Toolbar with high contrast icons and visible text labels
        self.toolbar = QToolBar(t("app.toolbar.title"))
        self.toolbar.setMovable(False)
        self.toolbar.setToolButtonStyle(Qt.ToolButtonStyle.ToolButtonTextBesideIcon)
        self.addToolBar(self.toolbar)

        self.toolbar.addAction(self.action_download_plm)
        self.toolbar.addAction(self.action_bom_filter)
        self.toolbar.addAction(self.action_standalone_filter)
        self.toolbar.addAction(self.action_bom_update)
        self.toolbar.addAction(self.action_quick_view_cttt)
        self.toolbar.addAction(self.action_rev_list_compare)
        self.toolbar.addSeparator()
        self.toolbar.addAction(self.action_goto_leader)
        self.toolbar.addAction(self.action_goto_member)
        self.toolbar.addSeparator()
        self.toolbar.addAction(self.action_theme)
        self.toolbar.addAction(self.action_settings)
        self.toolbar.addSeparator()

        # Language selector on Toolbar
        self.lang_combo = QComboBox(self.toolbar)
        self.lang_combo.setMinimumWidth(110)
        self.lang_combo.setToolTip(t("app.toolbar.language_tooltip"))
        for code, name in SUPPORTED_LANGUAGES.items():
            self.lang_combo.addItem(name, code)
        curr_idx = self.lang_combo.findData(get_i18n().current_language)
        if curr_idx >= 0:
            self.lang_combo.setCurrentIndex(curr_idx)
        self.lang_combo.currentIndexChanged.connect(self._on_toolbar_lang_changed)
        self.toolbar.addWidget(self.lang_combo)

        # Listen to theme changed signal to re-render all icons dynamically
        self.theme_mgr.theme_changed.connect(self._on_theme_changed)

    def _on_toolbar_lang_changed(self, index: int) -> None:
        lang_code = self.lang_combo.itemData(index)
        if lang_code:
            self.change_language(str(lang_code))

    def change_language(self, lang_code: str) -> None:
        """Switch active language at runtime and persist to configuration."""
        if get_i18n().set_language(lang_code):
            save_language_preference(lang_code, config_path=self.config_path)

    def _setup_status_bar(self) -> None:
        """Create informative status bar with author credit and connection pills."""
        self.status_bar = QStatusBar()
        self.status_bar.setMinimumHeight(28)
        self.status_bar.setContentsMargins(6, 2, 6, 2)
        self.setStatusBar(self.status_bar)

        self.lbl_status_msg = QLabel(t("app.status.ready"))
        self.lbl_status_msg.setStyleSheet("padding-left: 6px; font-weight: 500;")
        self.status_bar.addWidget(self.lbl_status_msg, 1)

        self.btn_toggle_log = QPushButton(t("app.status.btn_log"))
        self.btn_toggle_log.setIcon(self.theme_mgr.get_styled_icon("clipboard"))
        self.btn_toggle_log.setToolTip(t("app.status.btn_log_tooltip"))
        self.btn_toggle_log.setFixedHeight(22)
        self.btn_toggle_log.setStyleSheet(
            "QPushButton { min-height: 0px; max-height: 22px; padding: 1px 8px; font-size: 11px; font-weight: 600; border-radius: 3px; }"
        )
        self.btn_toggle_log.clicked.connect(self._toggle_logging_dock)
        self.status_bar.addWidget(self.btn_toggle_log)

        # Author Credit
        self.lbl_author = QLabel(t("app.status.author"))
        self.lbl_author.setStyleSheet("font-weight: bold; margin-right: 16px;")
        self.status_bar.addPermanentWidget(self.lbl_author)

        # Source mode indicators (neutral static labels — do NOT block startup probing TC/SAP)
        self.lbl_tc_indicator = QLabel(t("app.status.tc_connected"))
        self.lbl_tc_indicator.setStyleSheet("color: #64748B; font-weight: 600; margin-right: 10px;")
        self.status_bar.addPermanentWidget(self.lbl_tc_indicator)

        self.lbl_sap_indicator = QLabel(t("app.status.sap_ready"))
        self.lbl_sap_indicator.setStyleSheet("color: #64748B; font-weight: 600; margin-right: 10px;")
        self.status_bar.addPermanentWidget(self.lbl_sap_indicator)

        try:
            self._active_ver = AppUpdateManager(self.base_dir).get_active_version()
        except Exception:
            self._active_ver = "unknown"
        self._build_ver = get_build_version()

        self.lbl_version = QLabel(f"v{self._build_ver}")
        self._refresh_version_label()
        self.status_bar.addPermanentWidget(self.lbl_version)

    def _refresh_version_label(self) -> None:
        build_ver = getattr(self, "_build_ver", get_build_version())
        active_ver = getattr(self, "_active_ver", "unknown")
        if build_ver != active_ver and build_ver != "unknown":
            self.lbl_version.setText(f"v{build_ver} ⚠")
            self.lbl_version.setToolTip(
                t("app.status.version_mismatch_tooltip", build_ver=build_ver, active_ver=active_ver)
            )
            self.lbl_version.setStyleSheet("margin-right: 8px; font-weight: bold; color: #F59E0B;")
        else:
            self.lbl_version.setText(f"v{build_ver}")
            self.lbl_version.setToolTip(t("app.status.version_running_tooltip", build_ver=build_ver))
            self.lbl_version.setStyleSheet("margin-right: 8px; font-weight: bold;")

    def retranslate_ui(self, *_args: object) -> None:
        """Dynamically refresh all main window menus, toolbars, tabs, and status bar on language change."""
        self.setWindowTitle(t("app.window_title"))

        if hasattr(self, "tabs") and self.tabs.count() >= 2:
            self.tabs.setTabText(0, t("app.tab.leader"))
            self.tabs.setTabText(1, t("app.tab.member"))

        self.file_menu.setTitle(t("app.menu.system"))
        self.action_download_plm.setText(t("app.action.download_plm"))
        self.action_download_plm.setToolTip(t("app.action.download_plm_tooltip"))
        self.action_settings.setText(t("app.action.settings"))
        self.action_settings.setToolTip(t("app.action.settings_tooltip"))
        self.action_bom_filter.setText(t("app.action.bom_filter"))
        self.action_bom_filter.setToolTip(t("app.action.bom_filter_tooltip"))
        self.action_standalone_filter.setText(t("app.action.standalone_filter"))
        self.action_standalone_filter.setToolTip(t("app.action.standalone_filter_tooltip"))
        self.action_bom_update.setText(t("app.action.bom_update"))
        self.action_bom_update.setToolTip(t("app.action.bom_update_tooltip"))
        self.action_quick_view_cttt.setText(t("app.action.quick_view_cttt"))
        self.action_quick_view_cttt.setToolTip(t("app.action.quick_view_cttt_tooltip"))
        self.action_rev_list_compare.setText(t("app.action.rev_list_compare"))
        self.action_rev_list_compare.setToolTip(t("app.action.rev_list_compare_tooltip"))
        self._update_theme_action(self.theme_mgr.current_theme)
        self.action_toggle_log.setText(t("app.action.toggle_log"))
        self.action_toggle_log.setToolTip(t("app.action.toggle_log_tooltip"))
        self.action_exit.setText(t("app.action.exit"))

        self.mode_menu.setTitle(t("app.menu.workspace"))
        self.action_goto_leader.setText(t("app.action.goto_leader"))
        self.action_goto_member.setText(t("app.action.goto_member"))

        self.lang_menu.setTitle(t("app.menu.language"))
        curr_lang = get_i18n().current_language
        for code, act in self.lang_actions.items():
            act.setChecked(code == curr_lang)

        if hasattr(self, "lang_combo"):
            self.lang_combo.setToolTip(t("app.toolbar.language_tooltip"))
            idx = self.lang_combo.findData(curr_lang)
            if idx >= 0 and self.lang_combo.currentIndex() != idx:
                self.lang_combo.blockSignals(True)
                self.lang_combo.setCurrentIndex(idx)
                self.lang_combo.blockSignals(False)

        self.help_menu.setTitle(t("app.menu.help"))
        # The dock renames its own action together with its title
        self.guide_panel.setWindowTitle(t("guide.title"))
        self.action_guide_panel.setText(t("guide.toolbar"))
        self.action_guide_panel.setToolTip(t("guide.toolbar_tooltip"))
        if hasattr(self, "action_user_guide"):
            self.action_user_guide.setText(t("app.action.user_guide"))
            self.action_user_guide.setToolTip(t("app.action.user_guide_tooltip"))
        self.action_check_updates.setText(t("app.action.check_updates"))
        self.action_open_logs.setText(t("app.action.open_logs"))
        self.action_open_logs.setToolTip(t("app.action.open_logs_tooltip"))
        if hasattr(self, "action_send_error_log"):
            self.action_send_error_log.setText(self._get_send_error_log_label())
        self.action_about.setText(t("app.action.about"))

        self.toolbar.setWindowTitle(t("app.toolbar.title"))
        self.log_dock.setWindowTitle(t("app.log_dock.title"))

        self.lbl_status_msg.setText(t("app.status.ready"))
        self.btn_toggle_log.setText(t("app.status.btn_log"))
        self.btn_toggle_log.setToolTip(t("app.status.btn_log_tooltip"))
        self.lbl_author.setText(t("app.status.author"))
        self.lbl_tc_indicator.setText(t("app.status.tc_connected"))
        self.lbl_sap_indicator.setText(t("app.status.sap_ready"))
        self._refresh_version_label()

    @staticmethod
    def _guide_settings() -> QSettings:
        return QSettings("SSBOM", "SSBOM Manager")

    def _setup_guide_panel(self) -> None:
        """Virtual BOM employee on the right, opened by the first toolbar button."""
        self.guide_panel = GuidePanel(self)
        self.guide_panel.open_full_guide.connect(self._open_user_guide)
        self.addDockWidget(Qt.DockWidgetArea.RightDockWidgetArea, self.guide_panel)
        self.guide_panel.hide()

        self.action_guide_panel = self.guide_panel.toggleViewAction()
        self.action_guide_panel.setText(t("guide.toolbar"))
        self.action_guide_panel.setToolTip(t("guide.toolbar_tooltip"))
        avatar = get_asset_path(AVATAR_FILE)
        self.action_guide_panel.setIcon(QIcon(str(avatar)) if avatar else self.theme_mgr.get_styled_icon("info"))
        first = self.toolbar.actions()[0]
        self.toolbar.insertAction(first, self.action_guide_panel)
        self.toolbar.insertSeparator(first)
        guide_button = self.toolbar.widgetForAction(self.action_guide_panel)
        guide_button.setObjectName("guideToolButton")
        guide_button.setStyleSheet(
            "#guideToolButton { background: #22704F; color: white; border-radius: 6px; padding: 4px 12px; font-weight: bold; }"
            "#guideToolButton:hover { background: #2C8C64; }"
        )
        self.help_menu.insertAction(self.action_user_guide, self.action_guide_panel)

        self.tabs.currentChanged.connect(self._sync_guide_screen)
        self.leader_view.step_stack.currentChanged.connect(self._sync_guide_screen)
        self._sync_guide_screen()

    def _sync_guide_screen(self, *_args: object) -> None:
        on_member = self.tabs.currentWidget() is self.member_view
        self.guide_panel.set_screen("member" if on_member else f"leader{self.leader_view.step_stack.currentIndex() + 1}")

    def _setup_logging_dock(self) -> None:
        """Setup dockable real-time logging console at bottom."""
        self.log_dock = QDockWidget(t("app.log_dock.title"), self)
        self.log_dock.setAllowedAreas(Qt.DockWidgetArea.BottomDockWidgetArea | Qt.DockWidgetArea.TopDockWidgetArea)

        dock_content = QWidget()
        dock_layout = QVBoxLayout(dock_content)
        dock_layout.setContentsMargins(4, 4, 4, 4)

        self.log_text_edit = QPlainTextEdit()
        self.log_text_edit.setReadOnly(True)
        self.log_text_edit.setMaximumBlockCount(1000)
        self.log_text_edit.setFont(QFont("Consolas", 10))
        dock_layout.addWidget(self.log_text_edit)

        self.log_dock.setWidget(dock_content)
        self.addDockWidget(Qt.DockWidgetArea.BottomDockWidgetArea, self.log_dock)
        self.log_dock.hide()  # Hidden by default to maximize table vertical space

        # Attach handler to root logger
        self.log_handler = QLogHandler()
        self.log_handler.new_record.connect(self.append_log)
        logging.getLogger().addHandler(self.log_handler)

    def _toggle_logging_dock(self) -> None:
        """Toggle visibility of the logging dock widget."""
        visible = not self.log_dock.isVisible()
        self.log_dock.setVisible(visible)
        if hasattr(self, "action_toggle_log"):
            self.action_toggle_log.setChecked(visible)

    def _on_log_dock_visibility_changed(self, visible: bool) -> None:
        """Sync action checked state with dock widget visibility."""
        if hasattr(self, "action_toggle_log"):
            self.action_toggle_log.setChecked(visible)

    @pyqtSlot(str)
    def append_log(self, text: str) -> None:
        """Append log message to the console widget."""
        self.log_text_edit.appendPlainText(text)

    def switch_view(self, tab_index: int) -> None:
        """Switch active role workspace."""
        if 0 <= tab_index < self.tabs.count():
            self.tabs.setCurrentIndex(tab_index)

    def open_settings_dialog(self) -> None:
        """Display configuration dialog and sync updated paths.base_dir back to LeaderWorkspaceView."""
        from src.gui.settings_dialog import SettingsDialog
        eff_config_path = self.config_path
        if (
            eff_config_path is None
            and hasattr(self, "leader_view")
            and hasattr(self.leader_view, "step1_widget")
            and hasattr(self.leader_view.step1_widget, "_get_settings_path")
        ):
            eff_config_path = self.leader_view.step1_widget._get_settings_path()

        captured_cfg: list[dict[str, Any]] = []
        dlg = SettingsDialog(parent=self, config_path=eff_config_path)
        try:
            dlg.settings_saved.connect(captured_cfg.append)
            exec_res = dlg.exec()
            saved_cfg: dict[str, Any] | None = None
            if captured_cfg:
                saved_cfg = captured_cfg[-1]
            elif exec_res == QDialog.DialogCode.Accepted:
                saved_cfg = dlg.get_settings()
            if saved_cfg is not None:
                paths_sec = saved_cfg.get("paths") or {}
                new_base = str(paths_sec.get("base_dir") or "").strip()
                if (
                    new_base
                    and hasattr(self, "leader_view")
                    and hasattr(self.leader_view, "set_workspace_base_dir")
                ):
                    self.leader_view.set_workspace_base_dir(new_base, persist=False)
        finally:
            dlg.deleteLater()

    def open_bom_filter_dialog(self) -> None:
        """Display BOM filter rules configuration dialog."""
        from src.gui.bom_filter_dialog import BOMFilterConfigDialog
        current_model = None
        if hasattr(self, "leader_view") and hasattr(self.leader_view, "state"):
            current_model = getattr(self.leader_view.state, "model_name", None)
        dlg = BOMFilterConfigDialog(initial_model=current_model, parent=self)
        try:
            dlg.exec()
        finally:
            dlg.deleteLater()

    def open_standalone_bom_filter_dialog(self) -> None:
        """Display standalone BOM filtering dialog for existing files."""
        from src.gui.standalone_bom_filter_dialog import StandaloneBOMFilterDialog
        current_model = None
        if hasattr(self, "leader_view") and hasattr(self.leader_view, "state"):
            current_model = getattr(self.leader_view.state, "model_name", None)
        dlg = StandaloneBOMFilterDialog(initial_model=current_model, parent=self)
        try:
            dlg.exec()
        finally:
            dlg.deleteLater()

    def open_bom_update_dialog(
        self,
        initial_dir: Optional[Path] = None,
        initial_bom_file: Optional[Path] = None,
    ) -> None:
        """Display standalone BOM update dialog for new PLM & R3 files (legacy VBA Buttons 7 & 8)."""
        from src.gui.bom_update_dialog import BOMUpdateDialog

        if initial_dir is None and initial_bom_file is not None:
            initial_dir = Path(initial_bom_file).parent
        if (
            initial_dir is None
            and hasattr(self, "tabs")
            and self.tabs.currentIndex() == 1
            and hasattr(self, "member_view")
        ):
            m_dir = getattr(self.member_view, "current_machine_dir", None)
            if m_dir and not is_incomplete_unc_path(m_dir) and safe_is_dir(m_dir):
                initial_dir = Path(m_dir)
        if initial_dir is None and hasattr(self, "leader_view"):
            lv = self.leader_view
            state = getattr(lv, "state", None)
            step4 = getattr(lv, "step4_widget", None)
            active_code = ""
            if step4 is not None and hasattr(step4, "combo_active_machine"):
                active_code = step4.combo_active_machine.currentText().strip().upper()
            candidates: list[Path] = []
            if state is not None:
                if active_code:
                    for m in getattr(state, "machines", []):
                        if (
                            not getattr(m, "is_excluded", False)
                            and getattr(m, "machine_code", "").strip().upper() == active_code
                            and getattr(m, "folder_path", None)
                        ):
                            candidates.append(Path(m.folder_path))
                last_bom = getattr(state, "last_bom_file", None)
                if last_bom:
                    candidates.append(Path(last_bom).parent)
                for m in getattr(state, "machines", []):
                    if not getattr(m, "is_excluded", False) and getattr(m, "folder_path", None):
                        candidates.append(Path(m.folder_path))
                if getattr(state, "base_dir", None):
                    candidates.append(Path(state.base_dir))
            if hasattr(lv, "_get_workspace_root"):
                try:
                    ws_root = lv._get_workspace_root()
                    if ws_root is not None:
                        candidates.append(Path(ws_root))
                except Exception:
                    pass
            for cand in candidates:
                if not is_incomplete_unc_path(cand) and safe_is_dir(cand):
                    initial_dir = cand
                    break
            if initial_dir is None and state is not None and getattr(state, "base_dir", None):
                if not is_incomplete_unc_path(state.base_dir):
                    initial_dir = Path(state.base_dir)
        dlg = BOMUpdateDialog(parent=self, initial_dir=initial_dir, initial_bom_file=initial_bom_file)
        try:
            dlg.exec()
        finally:
            dlg.deleteLater()

    def _collect_bom_dialog_context(
        self,
        initial_bom_file: Optional[Path] = None,
    ) -> tuple[Optional[Path], dict[str, Path], str | None]:
        """Resolve active BOM path, machine->BOM map, and active machine code across workspaces."""
        machine_bom_map: dict[str, Path] = {}
        active_machine: str | None = None
        if hasattr(self, "leader_view") and hasattr(self.leader_view, "step4_widget"):
            step4 = self.leader_view.step4_widget
            for code, card in getattr(step4, "_kanban_cards_by_code", {}).items():
                if card.status.bom_file and card.status.bom_file.exists():
                    machine_bom_map[code] = card.status.bom_file
            if hasattr(step4, "combo_active_machine"):
                active_machine = step4.combo_active_machine.currentText().strip() or None
            if initial_bom_file is None:
                last_bom = getattr(self.leader_view.state, "last_bom_file", None)
                if last_bom and Path(last_bom).exists():
                    initial_bom_file = Path(last_bom)
        if initial_bom_file is None and hasattr(self, "member_view"):
            m_dir = getattr(self.member_view, "current_machine_dir", None)
            m_code = getattr(self.member_view, "machine_code", "")
            if m_dir and m_code:
                for ext in (".xlsm", ".xlsx"):
                    cand = Path(m_dir) / f"BOM_{m_code}{ext}"
                    if safe_is_file(cand):
                        initial_bom_file = cand
                        break
        return initial_bom_file, machine_bom_map, active_machine

    def open_cttt_total_quick_view_dialog(
        self,
        initial_bom_file: Optional[Path] = None,
    ) -> None:
        """Display read-only CTTT_Total Quick-View & Member Over/Under-Entry Inspector."""
        from src.gui.cttt_total_quick_view_dialog import CtttTotalQuickViewDialog

        bom_file, machine_bom_map, active_machine = self._collect_bom_dialog_context(initial_bom_file)
        dlg = CtttTotalQuickViewDialog(
            bom_path=bom_file,
            machine_bom_map=machine_bom_map,
            initial_machine=active_machine,
            parent=self,
        )
        try:
            dlg.exec()
        finally:
            dlg.deleteLater()

    def open_rev_list_compare_dialog(
        self,
        initial_bom_file: Optional[Path] = None,
        initial_rev_list_file: Optional[Path] = None,
    ) -> None:
        """Display Design Rev List importer, R3 RevLev comparator, and Rev_List sheet injector."""
        from src.gui.rev_list_compare_dialog import RevListCompareDialog

        bom_file, machine_bom_map, active_machine = self._collect_bom_dialog_context(initial_bom_file)
        dlg = RevListCompareDialog(
            bom_path=bom_file,
            rev_list_path=initial_rev_list_file,
            machine_bom_map=machine_bom_map,
            initial_machine=active_machine,
            parent=self,
        )
        try:
            dlg.exec()
        finally:
            dlg.deleteLater()

    def _open_user_guide(self) -> None:
        """Open standalone interactive HTML user guide in the active UI language."""
        candidates: list[Path] = []
        if getattr(sys, "frozen", False):
            if hasattr(sys, "_MEIPASS"):
                candidates.append(Path(getattr(sys, "_MEIPASS")) / "docs" / "HUONG_DAN_SU_DUNG.html")
            exe_dir = Path(sys.executable).resolve().parent
            candidates.append(exe_dir / "_internal" / "docs" / "HUONG_DAN_SU_DUNG.html")
            candidates.append(exe_dir / "docs" / "HUONG_DAN_SU_DUNG.html")
        candidates.append(self.base_dir / "docs" / "HUONG_DAN_SU_DUNG.html")
        candidates.append(get_app_base_dir() / "docs" / "HUONG_DAN_SU_DUNG.html")
        lan_guide = normalize_cross_factory_unc_path(
            r"\\fstvn01.kdtvn.local\Data\00_KDTVN Common(KDTVN共通)\⑤Production Engineering(製造技術)"
            r"\Hang muc can luu\Vinh\Pm_sosanhBOM\HUONG_DAN_SU_DUNG.html"
        )
        if lan_guide:
            candidates.append(Path(lan_guide))

        guide_path: Path | None = None
        for cand in candidates:
            if safe_is_file(cand):
                guide_path = cand
                break

        if guide_path is None:
            QMessageBox.information(
                self,
                t("app.msg.user_guide_not_found_title"),
                t("app.msg.user_guide_not_found_body", path=self.base_dir / "docs" / "HUONG_DAN_SU_DUNG.html"),
            )
            return

        lang = get_i18n().current_language
        url = QUrl.fromLocalFile(str(guide_path))
        if lang in ("vi", "ja", "zh"):
            url.setFragment(lang)
        if not QDesktopServices.openUrl(url):
            try:
                import os

                os.startfile(str(guide_path))  # type: ignore[attr-defined]
            except Exception as exc:
                logger.warning("Failed to open user guide %s: %s", guide_path, exc)

    def _open_logs_folder(self) -> None:
        """Open diagnostic crash logs directory."""
        from src.core.crash_handler import open_logs_folder
        if not open_logs_folder():
            QMessageBox.information(
                self,
                t("app.msg.crash_logs_title"),
                t("app.msg.crash_logs_body", path=self.base_dir / "logs"),
            )

    def _get_send_error_log_label(self) -> str:
        return t("app.action.send_error_log")

    def _send_diagnostic_log_to_lan(self) -> None:
        """Collect and upload diagnostic log to shared LAN server from main Help menu."""
        try:
            from src.core.error_telemetry import upload_diagnostic_report

            dock_log = ""
            if hasattr(self, "log_text_edit"):
                try:
                    dock_log = self.log_text_edit.toPlainText()
                except Exception:
                    pass

            res = upload_diagnostic_report(
                source="main_menu_help",
                summary=self.lbl_status_msg.text() if hasattr(self, "lbl_status_msg") else "Main menu diagnostic upload",
                worker_log_text=dock_log,
            )
            inc_id = res.get("incident_id", "")
            remote_path = res.get("remote_txt_path") or res.get("local_txt_path") or ""
            if res.get("uploaded"):
                QMessageBox.information(
                    self,
                    t("plm_download.msg_log_uploaded_title"),
                    t("plm_download.msg_log_uploaded_body", inc_id=inc_id, path=remote_path),
                )
            else:
                QMessageBox.warning(
                    self,
                    t("plm_download.msg_log_saved_local_title"),
                    t(
                        "plm_download.msg_log_saved_local_body",
                        error=res.get("upload_error"),
                        inc_id=inc_id,
                        path=remote_path,
                    ),
                )
        except Exception as exc:
            QMessageBox.warning(
                self,
                t("plm_download.msg_log_error_title"),
                t("plm_download.msg_log_error_body", error=exc),
            )

    def _refresh_theme_icons(self) -> None:
        """Re-apply dynamic styled SVG icons across all actions, tabs, and window."""
        if hasattr(self, "action_download_plm"):
            self.action_download_plm.setIcon(self.theme_mgr.get_styled_icon("download"))
        if hasattr(self, "action_bom_filter"):
            self.action_bom_filter.setIcon(self.theme_mgr.get_styled_icon("filter"))
        if hasattr(self, "action_standalone_filter"):
            self.action_standalone_filter.setIcon(self.theme_mgr.get_styled_icon("filter"))
        if hasattr(self, "action_bom_update"):
            self.action_bom_update.setIcon(self.theme_mgr.get_styled_icon("refresh"))
        if hasattr(self, "action_quick_view_cttt"):
            self.action_quick_view_cttt.setIcon(self.theme_mgr.get_styled_icon("search"))
        if hasattr(self, "action_rev_list_compare"):
            self.action_rev_list_compare.setIcon(self.theme_mgr.get_styled_icon("check-circle"))
        if hasattr(self, "action_open_logs"):
            self.action_open_logs.setIcon(self.theme_mgr.get_styled_icon("folder"))
        if hasattr(self, "action_goto_leader"):
            self.action_goto_leader.setIcon(self.theme_mgr.get_styled_icon("users"))
        if hasattr(self, "action_goto_member"):
            self.action_goto_member.setIcon(self.theme_mgr.get_styled_icon("user-check"))
        if hasattr(self, "action_settings"):
            self.action_settings.setIcon(self.theme_mgr.get_styled_icon("settings"))
        if hasattr(self, "action_toggle_log"):
            self.action_toggle_log.setIcon(self.theme_mgr.get_styled_icon("clipboard"))
        if hasattr(self, "action_user_guide"):
            self.action_user_guide.setIcon(self.theme_mgr.get_styled_icon("info"))
        if hasattr(self, "action_check_updates"):
            self.action_check_updates.setIcon(self.theme_mgr.get_styled_icon("refresh"))
        if hasattr(self, "action_send_error_log"):
            self.action_send_error_log.setIcon(self.theme_mgr.get_styled_icon("clipboard"))
        if hasattr(self, "action_about"):
            self.action_about.setIcon(self.theme_mgr.get_styled_icon("info"))
        if hasattr(self, "btn_toggle_log"):
            self.btn_toggle_log.setIcon(self.theme_mgr.get_styled_icon("clipboard", size=QSize(14, 14)))
        if hasattr(self, "tabs") and self.tabs.count() >= 2:
            self.tabs.setTabIcon(0, self.theme_mgr.get_styled_icon("users"))
            self.tabs.setTabIcon(1, self.theme_mgr.get_styled_icon("user-check"))
        self.setWindowIcon(self.theme_mgr.get_styled_icon("layers"))
        if hasattr(self, "action_theme"):
            self._update_theme_action(self.theme_mgr.current_theme)

    def _on_theme_changed(self, effective_theme: str) -> None:
        """Handle theme change signal, notifying child views and updating icons."""
        self._refresh_theme_icons()
        if hasattr(self, "leader_view") and hasattr(self.leader_view, "on_theme_changed"):
            self.leader_view.on_theme_changed(effective_theme)
        if hasattr(self, "member_view") and hasattr(self.member_view, "on_theme_changed"):
            self.member_view.on_theme_changed(effective_theme)

    def _update_theme_action(self, theme: str) -> None:
        """Update theme toggle action icon and tooltip based on active theme."""
        effective = getattr(self.theme_mgr, "effective_theme", theme)
        if effective == "dark":
            self.action_theme.setIcon(self.theme_mgr.get_styled_icon("sun"))
            self.action_theme.setText(t("app.action.theme_dark"))
            self.action_theme.setToolTip(t("app.action.theme_dark_tooltip"))
        else:
            self.action_theme.setIcon(self.theme_mgr.get_styled_icon("moon"))
            self.action_theme.setText(t("app.action.theme_light"))
            self.action_theme.setToolTip(t("app.action.theme_light_tooltip"))

    def _toggle_theme(self) -> None:
        """Toggle between Light (Slate Industrial) and Dark (Industrial Dark Mode)."""
        new_theme = "dark" if self.theme_mgr.current_theme == "light" else "light"
        self.theme_mgr.set_theme(new_theme)
        theme_label = t("common.theme_light") if new_theme == "light" else t("common.theme_dark")
        self.lbl_status_msg.setText(t("app.status.theme_switched", theme=theme_label.upper()))
        logger.info("Switched theme to: %s", new_theme)

    def _on_member_submitted(self, info: dict[str, Any]) -> None:
        """Handle event when a member submits their CTTT data."""
        unit = info.get("sub_unit", "")
        author = info.get("author", "")
        count = info.get("item_count", 0)
        self.lbl_status_msg.setText(
            t("app.status.member_submitted", unit=unit, author=author, count=count)
        )
        logger.info("Member completed CTTT submission: %s (Unit: %s, %d items)", author, unit, count)

        # Refresh leader's submission board
        self.leader_view.scan_member_submissions()

    def _on_batch_finished(self, result: Any) -> None:
        """Handle event when leader finishes batch reconciliation."""
        self.lbl_status_msg.setText(
            t("app.status.batch_finished", status=result.overall_status)
        )

    def check_for_updates(self, interactive: bool = True) -> None:
        """Check for updates from LAN sources and present dialog if available."""
        try:
            update_mgr = AppUpdateManager(install_root=self.base_dir)
            current_ver = update_mgr.get_active_version()
            build_ver = get_build_version()
            if build_ver and build_ver != "unknown":
                current_ver = build_ver
            delivery = UpdateDeliveryService(base_dir=self.base_dir, current_version=current_ver)
            candidate = delivery.check_for_updates()

            if candidate:
                self._show_update_candidate(candidate, current_ver, delivery, update_mgr)
            elif interactive:
                QMessageBox.information(
                    self,
                    t("app.msg.update_up_to_date_title"),
                    t("app.msg.update_up_to_date_body", version=current_ver),
                )
        except Exception as exc:
            logger.error("Error during update check: %s", exc)
            if interactive:
                QMessageBox.warning(
                    self,
                    t("app.msg.update_check_failed_title"),
                    t(
                        "app.msg.update_check_failed_body",
                        error=sanitize_error_for_user(exc, "ERR_UPDATE_CHECK"),
                    ),
                )

    def _show_update_candidate(self, candidate: Any, current_ver: str, delivery: Any, update_mgr: Any) -> None:
        """Present update dialog on UI thread when candidate is found."""
        if getattr(self, "_active_update_dialog", None) is not None:
            if self._active_update_dialog.isVisible():
                return
        dlg = None
        try:
            dlg = UpdateDialog(
                parent=self,
                candidate=candidate,
                current_version=current_ver,
                delivery_service=delivery,
                update_manager=update_mgr,
            )
            self._active_update_dialog = dlg
            dlg.exec()
        except Exception as exc:
            logger.debug("Failed to display update dialog: %s", exc)
        finally:
            if dlg is not None:
                dlg.deleteLater()
            self._active_update_dialog = None

    def _prune_old_updates_background(self) -> None:
        """Run deferred cleanup of obsolete apps/downloads/backups after startup (Rule 4)."""
        try:
            AppUpdateManager(install_root=self.base_dir).prune_old_versions_async()
        except Exception as exc:
            logger.debug("Post-startup update prune skipped: %s", exc)

    def _on_silent_worker_finished(self, worker: Any) -> None:
        """Slot invoked when silent update worker finishes to clear reference cleanly."""
        if getattr(self, "_update_check_worker", None) is worker:
            self._update_check_worker = None

    def _check_updates_silent(self) -> None:
        """Silent update check triggered on application startup or periodically in background QThread."""
        worker = getattr(self, "_update_check_worker", None)
        if worker is not None:
            is_running = False
            try:
                is_running = worker.isRunning()
            except Exception:
                is_running = False

            if is_running:
                return
            try:
                worker.deleteLater()
            except Exception:
                pass
            self._update_check_worker = None

        worker = SilentUpdateCheckWorker(base_dir=self.base_dir, parent=None)
        worker.candidate_found.connect(self._show_update_candidate)
        worker.finished.connect(lambda w=worker: self._on_silent_worker_finished(w))
        worker.finished.connect(worker.deleteLater)
        self._update_check_worker = worker
        worker.start()

    def _attach_update_log(self) -> None:
        """Write updater activity (check, download, install, failures) to logs/update.log."""
        try:
            log_dir = self.base_dir / "logs"
            log_dir.mkdir(parents=True, exist_ok=True)
            handler = logging.FileHandler(log_dir / "update.log", encoding="utf-8")
            handler.setLevel(logging.INFO)
            handler.setFormatter(logging.Formatter("[%(asctime)s] [%(levelname)s] [%(name)s] %(message)s"))
            for name in ("app_updates", "update_delivery", "update_dialog", "update_security", __name__):
                lg = logging.getLogger(name)
                lg.setLevel(logging.INFO)
                lg.addHandler(handler)
            logging.getLogger(__name__).info(
                "Starting SSBOM build v%s (base_dir=%s)", get_build_version(), self.base_dir
            )
        except Exception as exc:
            logger.warning("Cannot attach update log: %s", exc)

    def _show_whats_new_once(self) -> None:
        """Show bundled release notes the first time a new build is launched."""
        build_ver = get_build_version()
        notes = get_build_release_notes()
        if build_ver == "unknown" or not notes:
            return
        marker = self.base_dir / "logs" / "last_seen_version.txt"
        try:
            if marker.is_file() and marker.read_text(encoding="utf-8").strip() == build_ver:
                return
            marker.parent.mkdir(parents=True, exist_ok=True)
            marker.write_text(build_ver, encoding="utf-8")
        except Exception as exc:
            logger.warning("Cannot persist last seen version: %s", exc)
        QMessageBox.information(self, t("app.msg.whats_new_title", version=build_ver), notes)

    def _show_about_dialog(self) -> None:
        """Show about software information."""
        active_ver = get_build_version()

        QMessageBox.about(
            self,
            t("app.msg.about_title"),
            t("app.msg.about_body", version=active_ver),
        )


def main() -> None:
    """Application entrypoint."""
    from src.core.crash_handler import setup_crash_protection
    setup_crash_protection()

    logging.basicConfig(level=logging.INFO, format="[%(asctime)s] [%(levelname)s] %(message)s")
    if "--health-check" in sys.argv:
        print("SSBOM Health Check: OK")
        sys.exit(0)
    app = QApplication(sys.argv)
    window = SSBOMMainWindow()
    window.show()
    exit_code = app.exec()
    # A NAS scan still running here made the normal teardown hang or crash, so end the process directly.
    finish_background_jobs()
    logging.shutdown()
    os._exit(exit_code)


if __name__ == "__main__":
    main()
