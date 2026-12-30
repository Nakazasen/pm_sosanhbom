"""One-click PLM/R3 update for many BOM workbooks."""

from __future__ import annotations

import os
from pathlib import Path
from typing import Any, Optional, Sequence

from PyQt6.QtCore import Qt, QThread, pyqtSignal
from PyQt6.QtWidgets import (
    QAbstractItemView,
    QCheckBox,
    QDialog,
    QFileDialog,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QMessageBox,
    QProgressBar,
    QPushButton,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)

from src.core.path_utils import is_incomplete_unc_path, safe_dialog_start_dir
from src.gui.async_scan import (
    GenerationalScanController,
    detach_running_qthread,
    is_qthread_running,
    should_run_async,
)
from src.gui.styles import apply_smart_dialog_geometry
from src.services.bom_batch_update import (
    BOMUpdateJob,
    BOMUpdateOutcome,
    discover_update_jobs,
    run_update_job,
)
from src.ui.i18n import get_i18n, sanitize_error_for_user, t

COL_CODE, COL_BOM, COL_PLM, COL_R3, COL_STATUS, COL_FOLDER = range(6)


class BOMBatchUpdateWorker(QThread):
    """Update the given workbooks one by one; one failure never stops the others."""

    job_started = pyqtSignal(int)
    job_finished = pyqtSignal(int, object)

    def __init__(
        self,
        jobs: Sequence[tuple[int, BOMUpdateJob]],
        *,
        do_plm: bool,
        do_r3: bool,
        archive_raw_files: bool,
        parent: Optional[QWidget] = None,
    ) -> None:
        super().__init__(parent)
        self.jobs = list(jobs)
        self.do_plm = do_plm
        self.do_r3 = do_r3
        self.archive_raw_files = archive_raw_files

    def run(self) -> None:
        for row, job in self.jobs:
            if self.isInterruptionRequested():
                return
            self.job_started.emit(row)
            self.job_finished.emit(
                row,
                run_update_job(
                    job,
                    do_plm=self.do_plm,
                    do_r3=self.do_r3,
                    archive_raw_files=self.archive_raw_files,
                ),
            )


class BOMBatchUpdateDialog(QDialog):
    """List every BOM with a waiting PLM/R3 file and update all ticked rows in one click."""

    def __init__(
        self,
        parent: Optional[QWidget] = None,
        *,
        root_dir: Optional[Path] = None,
        machine_dirs: Sequence[Path] = (),
    ) -> None:
        super().__init__(parent)
        self.jobs: list[BOMUpdateJob] = []
        self.outcomes: dict[int, BOMUpdateOutcome] = {}
        self._machine_dirs = [Path(d) for d in machine_dirs]
        self._worker: Optional[BOMBatchUpdateWorker] = None
        self._scan_ctrl = GenerationalScanController(self)
        self._init_ui()
        if root_dir is not None:
            self.txt_root.setText(str(root_dir))
        elif self._machine_dirs:
            self.txt_root.setText(os.path.commonpath([str(d) for d in self._machine_dirs]))
        self.retranslate_ui()
        get_i18n().subscribe(self.retranslate_ui)
        apply_smart_dialog_geometry(self, ideal_w=1080, ideal_h=620, min_w=720, min_h=400)
        if self._machine_dirs or root_dir is not None:
            self.scan()

    def _init_ui(self) -> None:
        layout = QVBoxLayout(self)
        self.lbl_desc = QLabel(self)
        self.lbl_desc.setWordWrap(True)
        layout.addWidget(self.lbl_desc)

        top = QHBoxLayout()
        self.lbl_root = QLabel(self)
        top.addWidget(self.lbl_root)
        self.txt_root = QLineEdit(self)
        self.txt_root.returnPressed.connect(self._scan_typed_root)
        top.addWidget(self.txt_root, 1)
        self.btn_browse = QPushButton(self)
        self.btn_browse.setAutoDefault(False)
        self.btn_browse.clicked.connect(self._browse)
        top.addWidget(self.btn_browse)
        self.btn_scan = QPushButton(self)
        self.btn_scan.setAutoDefault(False)
        self.btn_scan.clicked.connect(self._scan_typed_root)
        top.addWidget(self.btn_scan)
        layout.addLayout(top)

        self.table = QTableWidget(0, 6, self)
        self.table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.table.verticalHeader().setVisible(False)
        self.table.setWordWrap(False)
        self.table.setTextElideMode(Qt.TextElideMode.ElideMiddle)
        header = self.table.horizontalHeader()
        header.setSectionResizeMode(QHeaderView.ResizeMode.Interactive)
        header.setStretchLastSection(True)
        for col, width in ((COL_CODE, 120), (COL_BOM, 155), (COL_PLM, 165), (COL_R3, 160), (COL_STATUS, 170)):
            self.table.setColumnWidth(col, width)
        self.table.itemChanged.connect(lambda _item: self._sync_buttons())
        self.table.cellDoubleClicked.connect(self._open_row_folder)
        layout.addWidget(self.table, 1)

        opts = QHBoxLayout()
        self.btn_all = QPushButton(self)
        self.btn_all.setAutoDefault(False)
        self.btn_all.clicked.connect(lambda: self._check_rows(lambda _j: True))
        opts.addWidget(self.btn_all)
        self.btn_new = QPushButton(self)
        self.btn_new.setAutoDefault(False)
        self.btn_new.clicked.connect(lambda: self._check_rows(lambda j: j.has_new_source))
        opts.addWidget(self.btn_new)
        self.chk_plm = QCheckBox("PLM", self)
        self.chk_r3 = QCheckBox("R3", self)
        self.chk_archive = QCheckBox(self)
        for chk in (self.chk_plm, self.chk_r3, self.chk_archive):
            chk.setChecked(True)
            chk.toggled.connect(lambda _on: self._sync_buttons())
            opts.addWidget(chk)
        opts.addStretch()
        layout.addLayout(opts)

        self.progress = QProgressBar(self)
        self.progress.setValue(0)
        layout.addWidget(self.progress)
        self.lbl_status = QLabel(self)
        self.lbl_status.setWordWrap(True)
        layout.addWidget(self.lbl_status)

        bottom = QHBoxLayout()
        self.btn_run = QPushButton(self)
        self.btn_run.setMinimumHeight(34)
        self.btn_run.setAutoDefault(False)
        self.btn_run.clicked.connect(self.start)
        bottom.addWidget(self.btn_run, 1)
        self.btn_stop = QPushButton(self)
        self.btn_stop.setAutoDefault(False)
        self.btn_stop.clicked.connect(self._stop)
        bottom.addWidget(self.btn_stop)
        self.btn_close = QPushButton(self)
        self.btn_close.setAutoDefault(False)
        self.btn_close.clicked.connect(self.close)
        bottom.addWidget(self.btn_close)
        layout.addLayout(bottom)

    def retranslate_ui(self, *_args: object) -> None:
        self.setWindowTitle(t("bom_batch.title"))
        self.lbl_desc.setText(t("bom_batch.desc"))
        self.lbl_root.setText(t("bom_batch.root"))
        self.btn_browse.setText(t("bom_update.btn_browse_folder"))
        self.btn_scan.setText(t("bom_update.btn_rescan"))
        self.btn_all.setText(t("bom_batch.select_all"))
        self.btn_new.setText(t("bom_batch.select_new"))
        self.chk_archive.setText(t("bom_update.chk_archive_old"))
        self.btn_stop.setText(t("bom_batch.stop"))
        self.btn_close.setText(t("common.close"))
        self.table.setHorizontalHeaderLabels(
            [
                t("bom_batch.col_code"), "BOM", "PLM", "R3", t("bom_batch.col_status"), t("bom_batch.col_folder"),
            ]
        )
        self._sync_buttons()

    # --- Scan ---------------------------------------------------------------
    def _browse(self) -> None:
        chosen = QFileDialog.getExistingDirectory(
            self, t("bom_update.browse_folder_title"), safe_dialog_start_dir(self.txt_root.text())
        )
        if chosen:
            self.txt_root.setText(chosen)
            self._scan_typed_root()

    def _scan_typed_root(self) -> None:
        self._machine_dirs = []
        self.scan()

    def scan(self) -> None:
        """List updatable BOMs without moving or changing any file."""
        raw = self.txt_root.text().strip().strip('"')
        folders = self._machine_dirs or ([Path(raw)] if raw and not is_incomplete_unc_path(raw) else [])
        if not folders or self._busy():
            return
        self.lbl_status.setText(t("bom_batch.scanning"))
        self.btn_run.setEnabled(False)
        if should_run_async():
            self._scan_ctrl.submit_cancellable(
                lambda cancelled: discover_update_jobs(folders, is_cancelled=cancelled),
                on_result=self._show_jobs,
                on_error=lambda msg: self.lbl_status.setText(sanitize_error_for_user(msg)),
            )
        else:
            self._show_jobs(discover_update_jobs(folders))

    def _show_jobs(self, jobs: list[BOMUpdateJob]) -> None:
        self.jobs = jobs
        self.outcomes.clear()
        self.progress.setValue(0)
        self.table.blockSignals(True)
        self.table.setRowCount(len(jobs))
        for row, job in enumerate(jobs):
            values = (
                job.machine_code,
                job.bom_file.name,
                self._source_text(job.plm_file, job.plm_is_new),
                self._source_text(job.r3_file, job.r3_is_new),
                t("bom_batch.waiting") if job.has_new_source else t("bom_batch.not_newer"),
                str(job.machine_dir),
            )
            for col, text in enumerate(values):
                item = QTableWidgetItem(text)
                item.setToolTip(text)
                self.table.setItem(row, col, item)
            code = self.table.item(row, COL_CODE)
            code.setFlags(code.flags() | Qt.ItemFlag.ItemIsUserCheckable)
            code.setCheckState(Qt.CheckState.Checked if job.has_new_source else Qt.CheckState.Unchecked)
        self.table.blockSignals(False)
        new_count = sum(j.has_new_source for j in jobs)
        self.lbl_status.setText(t("bom_batch.found", total=len(jobs), new=new_count))
        self._sync_buttons()

    @staticmethod
    def _source_text(path: Optional[Path], is_new: bool) -> str:
        if path is None:
            return "—"
        return f"★ {path.name}" if is_new else path.name

    def _check_rows(self, wanted: Any) -> None:
        self.table.blockSignals(True)
        for row, job in enumerate(self.jobs):
            state = Qt.CheckState.Checked if wanted(job) else Qt.CheckState.Unchecked
            self.table.item(row, COL_CODE).setCheckState(state)
        self.table.blockSignals(False)
        self._sync_buttons()

    def _selected(self) -> list[tuple[int, BOMUpdateJob]]:
        """Ticked rows that have at least one file of the requested kinds."""
        return [
            (row, job)
            for row, job in enumerate(self.jobs)
            if self.table.item(row, COL_CODE).checkState() == Qt.CheckState.Checked
            and ((self.chk_plm.isChecked() and job.plm_file) or (self.chk_r3.isChecked() and job.r3_file))
        ]

    def _busy(self) -> bool:
        return is_qthread_running(self._worker)

    def _sync_buttons(self) -> None:
        busy = self._busy()
        count = len(self._selected())
        self.btn_run.setText(t("bom_batch.run", count=count))
        self.btn_run.setEnabled(count > 0 and not busy)
        self.btn_stop.setEnabled(busy)
        for w in (
            self.txt_root, self.btn_browse, self.btn_scan, self.btn_all, self.btn_new,
            self.chk_plm, self.chk_r3, self.chk_archive,
        ):
            w.setEnabled(not busy)

    # --- Run ----------------------------------------------------------------
    def start(self) -> None:
        """Update every ticked BOM."""
        selected = self._selected()
        if not selected or self._busy():
            return
        self.outcomes.clear()
        self.progress.setRange(0, len(selected))
        self.progress.setValue(0)
        worker = BOMBatchUpdateWorker(
            selected,
            do_plm=self.chk_plm.isChecked(),
            do_r3=self.chk_r3.isChecked(),
            archive_raw_files=self.chk_archive.isChecked(),
            parent=self,
        )
        self._worker = worker
        worker.job_started.connect(self._on_job_started)
        worker.job_finished.connect(self._on_job_finished)
        worker.finished.connect(self._on_all_finished)
        worker.start()
        self._sync_buttons()

    def _stop(self) -> None:
        if self._worker is not None:
            self._worker.requestInterruption()
            self.btn_stop.setEnabled(False)
            self.lbl_status.setText(t("bom_batch.stopping"))

    def _set_status(self, row: int, text: str) -> None:
        item = self.table.item(row, COL_STATUS)
        item.setText(text)
        item.setToolTip(text)

    def _on_job_started(self, row: int) -> None:
        self._set_status(row, t("bom_batch.running"))
        self.table.scrollToItem(self.table.item(row, COL_CODE))
        self.lbl_status.setText(t("bom_batch.running_one", name=self.jobs[row].bom_file.name))

    def _on_job_finished(self, row: int, outcome: BOMUpdateOutcome) -> None:
        self.outcomes[row] = outcome
        parts = [t("bom_batch.updated", sources=" + ".join(outcome.updated))] if outcome.updated else []
        parts += [sanitize_error_for_user(e) for e in outcome.errors]
        self._set_status(row, ("✓ " if outcome.ok else "✗ ") + "; ".join(parts))
        if outcome.ok:
            self.table.blockSignals(True)
            self.table.item(row, COL_CODE).setCheckState(Qt.CheckState.Unchecked)
            self.table.blockSignals(False)
        self.progress.setValue(len(self.outcomes))

    def _on_all_finished(self) -> None:
        planned = len(self._worker.jobs) if self._worker is not None else len(self.outcomes)
        if self._worker is not None:
            self._worker.deleteLater()
            self._worker = None
        failed = [o.job.machine_code for o in self.outcomes.values() if not o.ok]
        text = t(
            "bom_batch.summary",
            ok=len(self.outcomes) - len(failed),
            failed=len(failed),
            skipped=planned - len(self.outcomes),
        )
        if failed:
            text += "\n" + t("bom_batch.failed_list", codes=", ".join(failed))
        self.lbl_status.setText(text)
        self._sync_buttons()

    def _open_row_folder(self, row: int, _col: int) -> None:
        try:
            os.startfile(str(self.jobs[row].machine_dir))
        except OSError as exc:
            QMessageBox.warning(self, t("msg.error.open_folder_failed_title"), sanitize_error_for_user(exc))

    # --- Lifecycle ----------------------------------------------------------
    def reject(self) -> None:
        """Do not close mid-write: finish the current workbook first."""
        if self._busy():
            self._stop()
            return
        super().reject()

    def closeEvent(self, event: Any) -> None:
        if self._busy():
            self._stop()
            event.ignore()
            return
        super().closeEvent(event)

    def done(self, result: int) -> None:
        self._scan_ctrl.dispose()
        worker, self._worker = self._worker, None
        if worker is not None:
            detach_running_qthread(worker, signals=(worker.job_started, worker.job_finished))
        try:
            get_i18n().unsubscribe(self.retranslate_ui)
        except Exception:
            pass
        super().done(result)
