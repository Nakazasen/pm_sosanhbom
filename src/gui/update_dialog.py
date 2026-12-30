"""Update Dialog for SSBOM Manager.

Provides a clean PyQt6 interface for checking, reviewing release notes,
downloading (.mpdelta / .mpupdate with automatic full fallback), installing,
and deterministically restarting via SSBOM_Launcher --wait-for-pid.
"""

from __future__ import annotations

import logging
import os
import subprocess
import sys
import threading
from typing import Optional

from PyQt6.QtCore import Qt, QThread, pyqtSignal, pyqtSlot
from PyQt6.QtGui import QFont
from PyQt6.QtWidgets import (
    QApplication,
    QDialog,
    QFrame,
    QHBoxLayout,
    QLabel,
    QProgressBar,
    QPushButton,
    QTextEdit,
    QVBoxLayout,
    QWidget,
)

from src.gui.styles import (
    apply_smart_dialog_geometry,
    ensure_window_fits_screen,
    get_theme_manager,
)
from src.services.app_updates import AppUpdateManager
from src.services.update_delivery import UpdateCandidate, UpdateDeliveryService
from src.ui.i18n import format_number, get_i18n, sanitize_error_for_user, t

logger = logging.getLogger("update_dialog")


class UpdateWorker(QThread):
    """Background worker thread performing non-blocking download and installation."""

    progress_signal = pyqtSignal(int, int)  # (downloaded_bytes, total_bytes)
    status_signal = pyqtSignal(str)
    finished_signal = pyqtSignal(bool, str)

    def __init__(
        self,
        delivery_service: UpdateDeliveryService,
        update_manager: AppUpdateManager,
        candidate: UpdateCandidate,
    ) -> None:
        super().__init__()
        self.delivery_service = delivery_service
        self.update_manager = update_manager
        self.candidate = candidate

    def run(self) -> None:
        try:
            self.status_signal.emit(t("update_dialog.status_downloading"))

            def on_progress(copied: int, total: int) -> None:
                self.progress_signal.emit(copied, total)

            cached_pkg = self.delivery_service.download_package(
                self.candidate, progress_callback=on_progress
            )

            self.status_signal.emit(t("update_dialog.status_verifying"))
            try:
                self.update_manager.install_update_package(cached_pkg)
            except Exception as delta_exc:
                from src.services.update_security import is_disk_full_error

                if (
                    not is_disk_full_error(delta_exc)
                    and getattr(self.candidate, "is_delta", False)
                    and getattr(self.candidate, "fallback_package_name", None)
                ):
                    logger.warning(
                        "Delta install failed (%s); falling back to full package %s",
                        delta_exc,
                        self.candidate.fallback_package_name,
                    )
                    self.status_signal.emit(t("update_dialog.status_fallback_full"))
                    full_pkg = self.delivery_service.download_fallback_package(
                        self.candidate, progress_callback=on_progress
                    )
                    self.status_signal.emit(t("update_dialog.status_verifying"))
                    self.update_manager.install_update_package(full_pkg)
                else:
                    raise

            self.delivery_service.clear_pending_update_marker()
            self.status_signal.emit(t("update_dialog.status_success"))
            self.finished_signal.emit(
                True,
                t("update_dialog.msg_updated_success", version=self.candidate.version),
            )
        except Exception as exc:
            logger.error("Update process failed in worker: %s", exc)
            from src.services.update_security import is_disk_full_error

            if is_disk_full_error(exc):
                safe_msg = t("update_dialog.err_disk_full", path=str(self.update_manager.install_root))
            else:
                safe_msg = sanitize_error_for_user(exc)
            self.status_signal.emit(t("update_dialog.status_error", error=safe_msg))
            self.finished_signal.emit(False, safe_msg)


class UpdateDialog(QDialog):
    """Dialog displaying release notes and controlling update execution."""

    def __init__(
        self,
        parent: Optional[QWidget],
        candidate: UpdateCandidate,
        current_version: str,
        delivery_service: UpdateDeliveryService,
        update_manager: AppUpdateManager,
    ) -> None:
        super().__init__(parent)
        self.candidate = candidate
        self.current_version = current_version
        self.delivery_service = delivery_service
        self.update_manager = update_manager
        self.worker: Optional[UpdateWorker] = None
        self._state: str = "idle"  # idle | success | error

        self.setWindowTitle(t("update_dialog.title"))
        self.setModal(True)

        self._init_ui()
        apply_smart_dialog_geometry(
            self,
            ideal_w=580,
            ideal_h=460,
            min_w=480,
            min_h=380,
            max_w_ratio=0.92,
            max_h_ratio=0.86,
            margin_bottom=20,
        )
        get_i18n().subscribe(self.retranslate_ui)

    def showEvent(self, event: object) -> None:
        super().showEvent(event)  # type: ignore[arg-type]
        ensure_window_fits_screen(self, margin_bottom=20)

    def _unsubscribe_i18n(self) -> None:
        try:
            get_i18n().unsubscribe(self.retranslate_ui)
        except Exception:
            pass

    def _cleanup_resources(self) -> None:
        from src.gui.async_scan import detach_running_qthread

        wk = getattr(self, "worker", None)
        if wk is not None:
            self.worker = None
            detach_running_qthread(
                wk,
                wait_ms=800,
                signals=(wk.progress_signal, wk.status_signal, wk.finished_signal),
            )
        self._unsubscribe_i18n()

    def done(self, result: int) -> None:
        self._cleanup_resources()
        super().done(result)

    def closeEvent(self, event: object) -> None:
        self._cleanup_resources()
        super().closeEvent(event)  # type: ignore[arg-type]

    @staticmethod
    def _palette(is_dark: bool) -> dict[str, str]:
        """Theme-aware colors: every background is paired with an explicit text color."""
        if is_dark:
            return {
                "card_bg": "#151D2A", "border": "#2A374A", "text": "#F1F5F9",
                "muted": "#94A3B8", "title": "#60A5FA", "new": "#4ADE80",
                "edit_bg": "#0B0F17", "ok": "#4ADE80", "err": "#F87171",
            }
        return {
            "card_bg": "#F8FAFC", "border": "#CBD5E1", "text": "#0F172A",
            "muted": "#475569", "title": "#1D4ED8", "new": "#15803D",
            "edit_bg": "#FFFFFF", "ok": "#15803D", "err": "#B91C1C",
        }

    def _format_meta_info_text(self) -> str:
        size_mb = format_number(self.candidate.package_size / (1024 * 1024), decimals=2)
        if getattr(self.candidate, "is_delta", False):
            return t(
                "update_dialog.meta_info_delta",
                size_mb=size_mb,
                changed=int(getattr(self.candidate, "changed_files", 0) or 0),
            )
        return t("update_dialog.meta_info", size_mb=size_mb)

    def _init_ui(self) -> None:
        theme_mgr = get_theme_manager()
        self.setWindowIcon(theme_mgr.get_styled_icon("refresh"))
        self._colors = c = self._palette(theme_mgr.is_dark())

        layout = QVBoxLayout(self)
        layout.setSpacing(12)

        header_card = QFrame()
        header_card.setObjectName("update_header_card")
        header_card.setStyleSheet(
            f"QFrame#update_header_card {{ background-color: {c['card_bg']}; "
            f"border: 1px solid {c['border']}; border-radius: 6px; }}"
            f"QFrame#update_header_card QLabel {{ background: transparent; border: none; color: {c['text']}; }}"
        )
        card_layout = QVBoxLayout(header_card)
        card_layout.setContentsMargins(14, 12, 14, 12)
        card_layout.setSpacing(6)

        self.title_lbl = QLabel(t("update_dialog.header_ready"))
        title_font = QFont()
        title_font.setPointSize(12)
        title_font.setBold(True)
        self.title_lbl.setFont(title_font)
        self.title_lbl.setStyleSheet(f"color: {c['title']};")
        card_layout.addWidget(self.title_lbl)

        self.version_info = QLabel(
            t(
                "update_dialog.version_compare",
                muted_color=c["muted"],
                current_version=self.current_version,
                new_color=c["new"],
                new_version=self.candidate.version,
            )
        )
        self.version_info.setTextFormat(Qt.TextFormat.RichText)
        card_layout.addWidget(self.version_info)

        self.meta_info = QLabel(self._format_meta_info_text())
        self.meta_info.setStyleSheet(f"color: {c['muted']}; font-size: 11px;")
        card_layout.addWidget(self.meta_info)

        layout.addWidget(header_card)

        self.notes_lbl = QLabel(t("update_dialog.notes_label"))
        self.notes_lbl.setStyleSheet(f"font-weight: bold; color: {c['text']};")
        layout.addWidget(self.notes_lbl)

        self.notes_edit = QTextEdit()
        self.notes_edit.setReadOnly(True)
        self.notes_edit.setPlainText(self.candidate.release_notes or t("update_dialog.no_notes"))
        self.notes_edit.setStyleSheet(
            f"QTextEdit {{ background-color: {c['edit_bg']}; color: {c['text']}; "
            f"border: 1px solid {c['border']}; border-radius: 4px; padding: 6px; }}"
        )
        layout.addWidget(self.notes_edit)

        self.progress_bar = QProgressBar()
        self.progress_bar.setRange(0, 100)
        self.progress_bar.setValue(0)
        self.progress_bar.setTextVisible(True)
        self.progress_bar.setVisible(False)
        layout.addWidget(self.progress_bar)

        self.status_lbl = QLabel(t("update_dialog.status_ready_lan"))
        self.status_lbl.setStyleSheet(f"color: {c['muted']}; font-style: italic;")
        layout.addWidget(self.status_lbl)

        btn_layout = QHBoxLayout()
        btn_layout.addStretch()

        self.btn_cancel = QPushButton(t("update_dialog.btn_later"))
        self.btn_cancel.setIcon(theme_mgr.get_styled_icon("x-circle"))
        self.btn_cancel.clicked.connect(self.reject)
        btn_layout.addWidget(self.btn_cancel)

        self.btn_action = QPushButton(t("update_dialog.btn_update_now"))
        self.btn_action.setIcon(theme_mgr.get_styled_icon("download", color="#FFFFFF"))
        self.btn_action.setStyleSheet(
            "background-color: #0d6efd; color: white; font-weight: bold; padding: 6px 16px; border-radius: 4px;"
        )
        self.btn_action.clicked.connect(self._start_update)
        btn_layout.addWidget(self.btn_action)

        layout.addLayout(btn_layout)

    def retranslate_ui(self, *_args: object) -> None:
        """Refresh UI strings on runtime language change."""
        c = self._colors
        self.setWindowTitle(t("update_dialog.title"))
        self.title_lbl.setText(t("update_dialog.header_ready"))
        self.version_info.setText(
            t(
                "update_dialog.version_compare",
                muted_color=c["muted"],
                current_version=self.current_version,
                new_color=c["new"],
                new_version=self.candidate.version,
            )
        )
        self.meta_info.setText(self._format_meta_info_text())
        self.notes_lbl.setText(t("update_dialog.notes_label"))
        if not self.candidate.release_notes:
            self.notes_edit.setPlainText(t("update_dialog.no_notes"))
        self.btn_cancel.setText(t("update_dialog.btn_later"))
        if self._state == "success":
            self.btn_action.setText(t("update_dialog.btn_restart_now"))
        elif self._state == "error":
            self.btn_action.setText(t("common.retry"))
        else:
            self.btn_action.setText(t("update_dialog.btn_update_now"))
            if not self.progress_bar.isVisible():
                self.status_lbl.setText(t("update_dialog.status_ready_lan"))

    def reject(self) -> None:
        """If user postpones an available delta update, pre-cache it for next startup promotion."""
        if (
            self._state == "idle"
            and getattr(self.candidate, "is_delta", False)
            and "PYTEST_CURRENT_TEST" not in os.environ
            and "pytest" not in sys.modules
        ):
            def _bg_cache_delta() -> None:
                try:
                    cached = self.delivery_service.download_package(self.candidate)
                    self.delivery_service.write_pending_update_marker(self.candidate, cached)
                except Exception as exc:
                    logger.debug("Background delta pre-cache skipped: %s", exc)

            threading.Thread(target=_bg_cache_delta, daemon=True).start()
        super().reject()

    def _start_update(self) -> None:
        """Start downloading and updating."""
        from src.gui.async_scan import is_qthread_running

        if is_qthread_running(self.worker):
            return

        self.btn_action.setEnabled(False)
        self.btn_cancel.setEnabled(False)
        self.progress_bar.setVisible(True)
        self.progress_bar.setValue(0)

        worker = UpdateWorker(
            self.delivery_service,
            self.update_manager,
            self.candidate,
        )
        self.worker = worker
        worker.progress_signal.connect(self._on_progress)
        worker.status_signal.connect(self._on_status)
        worker.finished_signal.connect(self._on_finished)

        def _cleanup_update_worker(w: QThread = worker) -> None:
            if self.worker is w:
                self.worker = None
            try:
                w.deleteLater()
            except RuntimeError:
                pass

        worker.finished.connect(_cleanup_update_worker)
        worker.start()

    @pyqtSlot(int, int)
    def _on_progress(self, copied: int, total: int) -> None:
        if total > 0:
            percent = int((copied / total) * 100)
            self.progress_bar.setValue(min(percent, 100))

    @pyqtSlot(str)
    def _on_status(self, msg: str) -> None:
        self.status_lbl.setText(msg)

    @pyqtSlot(bool, str)
    def _on_finished(self, success: bool, message: str) -> None:
        self.btn_cancel.setEnabled(True)
        theme_mgr = get_theme_manager()
        if success:
            self._state = "success"
            self.progress_bar.setValue(100)
            self.status_lbl.setText("✓ " + message)
            self.status_lbl.setStyleSheet(f"color: {self._colors['ok']}; font-weight: bold;")
            self.btn_action.setText(t("update_dialog.btn_restart_now"))
            self.btn_action.setIcon(theme_mgr.get_styled_icon("refresh", color="#FFFFFF"))
            self.btn_action.setEnabled(True)
            self.btn_action.setStyleSheet(
                "background-color: #198754; color: white; font-weight: bold; padding: 6px 16px; border-radius: 4px;"
            )
            self.btn_action.clicked.disconnect()
            self.btn_action.clicked.connect(self._restart_app)
        else:
            self._state = "error"
            self.status_lbl.setText("✗ " + message)
            self.status_lbl.setStyleSheet(f"color: {self._colors['err']}; font-weight: bold;")
            self.btn_action.setText(t("common.retry"))
            self.btn_action.setIcon(theme_mgr.get_styled_icon("rotate-ccw", color="#FFFFFF"))
            self.btn_action.setEnabled(True)
            self.btn_action.clicked.disconnect()
            self.btn_action.clicked.connect(self._start_update)

    def _restart_app(self) -> None:
        """Trigger deterministic process handoff via SSBOM_Launcher --wait-for-pid (Rule 5)."""
        logger.info("Restarting SSBOM application after update...")
        install_root = self.update_manager.install_root
        try:
            self.update_manager.clean_staging_cache()
        except Exception:
            pass

        wait_args = ["--wait-for-pid", str(os.getpid())]
        launcher_exe = install_root / "SSBOM_Launcher.exe"
        launcher_bat = install_root / "SSBOM_Launcher.bat"
        launcher_py = install_root / "SSBOM_Launcher.py"

        if launcher_exe.is_file():
            subprocess.Popen([str(launcher_exe)] + wait_args, cwd=str(install_root))
        elif launcher_bat.is_file():
            subprocess.Popen(["cmd.exe", "/c", str(launcher_bat)] + wait_args, cwd=str(install_root))
        elif launcher_py.is_file():
            subprocess.Popen([sys.executable, str(launcher_py)] + wait_args, cwd=str(install_root))

        parent_win = self.parentWidget()
        try:
            self.close()
        except Exception:
            pass
        if parent_win is not None:
            try:
                parent_win.close()
            except Exception:
                pass

        for stream in (sys.stdout, sys.stderr):
            try:
                if stream is not None:
                    stream.flush()
            except Exception:
                pass

        if "PYTEST_CURRENT_TEST" not in os.environ and "pytest" not in sys.modules:
            os._exit(0)
        app = QApplication.instance()
        if app is not None:
            app.quit()
