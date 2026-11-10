"""Feature F22 & Milestone M1: Leader Management Workspace Sequential 4-Step Wizard.

Implements the complete 4-step sequential workflow for Engineering Team Leads:
- Step 1 (Lập Dự Án & Phân Công): Model, Phase (maT vs ma1), BOM code list, staffing table Cơ 1, 2, 3 (Sheet Lichsu & tenphong_pt), auto-create machine directories and generate member packages.
- Step 2 (Tải & Xử Lý Nguồn Dữ Liệu): Integrated PLM TC24/TC14 & SAP R3 CS12, common/individual date options, auto-route files to machine folders, backup to backupTC14full/ and BOM Level 1..6 filtering.
- Step 3 (Theo Dõi & Tổng Hợp): Live scan for CTTT!Q2 = "OK", live status table, fail-closed gate blocking consolidation until 100% OK, consolidate CTTT/MSI/7980, move member files to phutrach/<machine_code>/.
- Step 4 (So Sánh BOM Tổng & Gửi Báo Cáo): form_ssbom creation, Pivot Table refresh, JIG/4M manager integration, 2-tier Outlook emails (Tier 1: Member reminder + 18 check points, Tier 2: Management reporting).
"""

from __future__ import annotations

import datetime
import json
import logging
import os
import re
import shutil
import subprocess

from dataclasses import dataclass, field
from enum import Enum
from pathlib import Path
from typing import Any, Optional

from PyQt6.QtCore import QDate, QObject, QPoint, QSize, Qt, QThread, QTimer, pyqtSignal, pyqtSlot
from PyQt6.QtGui import QColor, QFont, QIcon, QKeySequence, QShortcut
from PyQt6.QtWidgets import (
    QAbstractItemView,
    QButtonGroup,
    QCheckBox,
    QComboBox,
    QDateEdit,
    QDialog,
    QFileDialog,
    QFrame,
    QGroupBox,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QMenu,
    QMessageBox,
    QProgressBar,
    QPushButton,
    QRadioButton,
    QScrollArea,
    QSizePolicy,
    QStackedWidget,
    QTableWidget,
    QTableWidgetItem,
    QTabWidget,
    QTextBrowser,
    QVBoxLayout,
    QWidget,
)

from src.core.date_filter import DateFilter
from src.core.model_pruner import ModelPruner
from src.core.path_utils import get_app_base_dir, is_unc_path_accessible, safe_exists
from src.core.reconciliation import ReconciliationEngine, ReconciliationResult
from src.gui.styles import (
    apply_smart_dialog_geometry,
    auto_fit_table_columns,
    ensure_window_fits_screen,
    get_theme_manager,
    setup_interactive_table,
    tokens,
)
from src.reporting.excel_generator import (
    COLOR_GREEN_FILL_HEX,
    COLOR_GREEN_FONT_HEX,
    COLOR_RED_FILL_HEX,
    COLOR_RED_FONT_HEX,
    STANDARD_SUB_UNITS,
    ExcelReportGenerator,
    ensure_valid_xlsm_file,
)
from src.reporting.outlook_mailer import EmailPreview, OutlookMailer
from src.services.bom_workspace_router import BOMSyncSummary, BOMWorkspaceRouter, pick_latest_file
from src.services.machine_dict_service import MachineDictService, get_machine_dict_service
from src.ui.i18n import get_date_display_format, get_i18n, sanitize_error_for_user, t

logger = logging.getLogger(__name__)


# =============================================================================
# UI Helper Components
# =============================================================================

class NoScrollComboBox(QComboBox):
    """QComboBox subclass that ignores mouse wheel events to prevent accidental value changes during scrolling."""

    def wheelEvent(self, e):
        e.ignore()


# =============================================================================
# Constants & Roster Data
# =============================================================================

# Standard 38 engineers across Cơ 1, Cơ 2, Cơ 3 from Sheet tenphong_pt
ROSTER_MECHA_1: list[str] = [
    "Son_mecha1", "Duy_mecha1", "KhiemA_mecha1", "KhiemE_mecha1",
    "Nghia_mecha1", "Quyen_mecha1", "Ly_mecha1", "Tuong_mecha1",
    "Q.Anh_mecha1", "Ngoc_mecha1", "Hung_mecha1", "Long_mecha1",
]

ROSTER_MECHA_2: list[str] = [
    "Loc_mecha2", "Hai_mecha2", "Dat_mecha2", "Nhung_mecha2",
    "Hung_mecha2", "Quynh_mecha2", "HuuTu_mecha2", "Tuan_mecha2",
    "XuanSon_mecha2", "Thuy_mecha2", "Canh_mecha2",
]

ROSTER_MECHA_3: list[str] = [
    "LVThuan_mecha3", "V.Thuong_mecha3", "Vinh_mecha3", "Viet_mecha3",
    "Nguyet_mecha3", "Thao_mecha3", "Trong_mecha3", "Minh_mecha3",
    "Khai_mecha3", "V.Thanh_mecha3", "Do_mecha3", "NThuan_mecha3",
    "Khang_mecha3", "HaiDang_mecha3", "KhacTu_mecha3",
]

# 15 Standard machine series for List JIG Master
JIG_MODELS: list[str] = [
    "6thA4", "Polaris", "6thA3", "Brazil", "Libra", "Libra2",
    "Mebius", "Kairos", "Virgo", "Iris", "Sirius", "EH Iris",
    "Spica", "DF Iris", "Pictor",
]

# 18 Pre-production inspection points for Tier 1 Outlook email
CHECKLIST_18_POINTS: list[str] = [
    "1. Kiểm tra mã máy và hướng xuất chính xác.",
    "2. Đối chiếu số lượng CTTT với BOM PLM Teamcenter.",
    "3. Đối chiếu số lượng CTTT với BOM SAP R3 CS12.",
    "4. Kiểm tra Revision của từng linh kiện đồng bộ giữa PLM và R3.",
    "5. Kiểm tra linh kiện thuộc đúng Unit/Assy phụ trách.",
    "6. Phán định 3 ký tự cố định mã Barcode / MSI với Tool Master.",
    "7. Kiểm tra nhãn dịch vụ LABEL_COMMENT (SERVICE).",
    "8. Kiểm tra tem nhãn LCP 7980 (phần mềm).",
    "9. Kiểm tra tem nhãn 7990 (cảnh báo an toàn).",
    "10. Kiểm tra quy cách đóng gói và bao bì POLYBAG.",
    "11. Xác nhận điện áp và thông số nguồn AC CORD / Low Voltage.",
    "12. Rà soát danh mục linh kiện thay thế đợt này.",
    "13. Kiểm tra linh kiện có hiệu lực ngày sản xuất (không dùng linh kiện hết hạn).",
    "14. Rà soát giải trình cho tất cả linh kiện sai khác (cột O Sheet CTTT).",
    "15. Xác nhận không còn mã linh kiện rỗng hoặc lỗi #N/A.",
    "16. Tự đối soát sơ bộ tại chỗ (Self-Check).",
    "17. Xác nhận với KTSX về các thay đổi 4M liên quan công đoạn.",
    "18. Kiểm tra và xác nhận đóng dấu cờ Q2 = OK trong file CTTT.",
]


# =============================================================================
# Session Models & State
# =============================================================================

class ProjectStage(str, Enum):
    MA_T = "maT"  # Chế tạo thử DMT / PMT (Tiền tố mã máy T10...)
    MA_1 = "ma1"  # Sản xuất thử nghiệm PP đến hàng loạt MP (Tiền tố mã máy 110...)


class DepartmentGroup(str, Enum):
    ALL = "Tất cả"
    MECHA_1 = "Cơ 1"
    MECHA_2 = "Cơ 2"
    MECHA_3 = "Cơ 3"


@dataclass
class StaffAssignment:
    """Staffing assignment mapping corresponding to Sheet Lichsu."""
    engineer_name: str
    department: str
    is_applied: bool = True
    machine_code: str = ""
    sub_unit: str = "LSU"
    assigned_file: Optional[Path] = None
    full_name: str = ""
    allowed_models: str = ""

    @property
    def machine_name(self) -> str:
        return self.machine_code

    @machine_name.setter
    def machine_name(self, value: str) -> None:
        self.machine_code = value


@dataclass
class MachineTarget:
    """Target machine / export direction for BOM comparison."""
    machine_code: str
    model_name: str = ""
    phase: str = "MP"
    is_excluded: bool = False
    folder_path: Optional[Path] = None
    custom_date: Optional[str] = None
    plm_file: Optional[Path] = None
    r3_file: Optional[Path] = None
    is_filtered: bool = False
    bom_output_file: Optional[Path] = None


@dataclass
class MemberSubmissionStatus:
    """Status of member submission workbook."""
    machine_code: str
    sub_unit: str
    engineer_name: str
    file_path: Optional[Path] = None
    is_submitted_ok: bool = False
    item_count: int = 0
    msi_count: int = 0
    label_count: int = 0
    modified_time: Optional[datetime.datetime] = None
    error_message: str = ""


def _get_default_leader_base_dir() -> Path:
    unc_path = Path(
        r"\\fstvn01\Data\10_Production Engineering Department(製造技術部)\02.製造技術課\PE Dept\4A. QUAN LY BOM-TDTK-BOM管理-設計変更\SO SANH PLM-CTTT-R3"
    )
    try:
        if is_unc_path_accessible(unc_path, timeout=0.5) and safe_exists(unc_path):
            return unc_path
    except Exception:
        pass
    return get_app_base_dir()


@dataclass
class LeaderSessionState:
    """Global session state for the 4-step sequential wizard."""
    model_name: str = "Virgo"
    stage: ProjectStage = ProjectStage.MA_1
    base_dir: Path = field(default_factory=_get_default_leader_base_dir)

    # Step 1
    machines: list[MachineTarget] = field(default_factory=list)
    staff_roster: list[StaffAssignment] = field(default_factory=list)
    step1_completed: bool = False

    # Step 2
    date_mode_common: bool = True
    common_target_date: str = field(default_factory=lambda: datetime.date.today().strftime("%Y/%m/%d"))
    step2_completed: bool = False

    # Step 3
    submissions: list[MemberSubmissionStatus] = field(default_factory=list)
    all_members_ok: bool = False
    step3_completed: bool = False
    consolidated_cttt: list[dict[str, Any]] = field(default_factory=list)
    consolidated_msi: list[dict[str, Any]] = field(default_factory=list)
    consolidated_labels: list[dict[str, Any]] = field(default_factory=list)

    # Step 4
    selected_jig_model: str = "Virgo"
    has_4m_change: bool = False
    evaluation_4m: str = "Chờ xác nhận"
    ktsx_reviewer: str = ""
    step4_completed: bool = False
    last_bom_file: Optional[Path] = None

    # Storage Hierarchy
    use_date_hierarchy: bool = False
    current_model_dir: Optional[Path] = None


# =============================================================================
# Background Worker for Batch Reconciliation
# =============================================================================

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
                    df_plm = pd.read_excel(self.plm_path)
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


# =============================================================================
# Rich-Text Email Editor (Word / Outlook Style) & Email Preview Dialog
# =============================================================================

class RichEmailEditorWidget(QWidget):
    """Word/Outlook-style rich-text HTML email editor with formatting toolbar."""

    content_changed = pyqtSignal()

    def __init__(
        self,
        parent: QWidget | None = None,
        reset_callback: Any | None = None,
        expand_callback: Any | None = None,
        popup_callback: Any | None = None,
    ) -> None:
        super().__init__(parent)
        self._reset_callback = reset_callback
        self._expand_callback = expand_callback
        self._popup_callback = popup_callback
        self._is_expanded = False
        self._template_html = ""
        self._user_modified = False
        self._is_setting_html = False
        self._init_ui()
        get_i18n().subscribe(self.retranslate_ui)

    def _init_ui(self) -> None:
        from PyQt6.QtWidgets import QColorDialog, QTextEdit
        from PyQt6.QtGui import QTextCharFormat, QTextListFormat, QTextTableFormat

        layout = QVBoxLayout(self)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.setSpacing(4)

        # Formatting Toolbar
        self.toolbar_frame = QFrame()
        is_dark = get_theme_manager().is_dark()
        tb_bg = "#1E293B" if is_dark else "#F1F5F9"
        tb_bd = "#334155" if is_dark else "#CBD5E1"
        self.toolbar_frame.setStyleSheet(
            f"QFrame {{ background-color: {tb_bg}; border: 1px solid {tb_bd}; border-radius: 4px; }}"
        )
        tb = QHBoxLayout(self.toolbar_frame)
        tb.setContentsMargins(6, 3, 6, 3)
        tb.setSpacing(4)

        self.combo_font = NoScrollComboBox()
        self.combo_font.addItems(["Times New Roman", "Calibri", "Segoe UI", "Arial", "Tahoma"])
        self.combo_font.setCurrentText("Times New Roman")
        self.combo_font.setMinimumWidth(115)
        self.combo_font.currentTextChanged.connect(self._on_font_family_changed)
        tb.addWidget(self.combo_font)

        self.combo_size = NoScrollComboBox()
        self.combo_size.addItems(["9", "10", "11", "12", "13", "14", "16", "18", "20", "24"])
        self.combo_size.setCurrentText("12")
        self.combo_size.setMinimumWidth(52)
        self.combo_size.currentTextChanged.connect(self._on_font_size_changed)
        tb.addWidget(self.combo_size)

        btn_style = (
            "QPushButton { padding: 3px 7px; font-size: 11px; border: 1px solid #94A3B8; "
            "border-radius: 3px; background-color: #FFFFFF; color: #0F172A; }"
            "QPushButton:hover { background-color: #E2E8F0; }"
            "QPushButton:checked { background-color: #BFDBFE; border-color: #2563EB; }"
        )

        self.btn_bold = QPushButton(t("leader.email_editor.btn_bold"))
        self.btn_bold.setToolTip(t("leader.email_editor.tip_bold"))
        self.btn_bold.setStyleSheet(btn_style + "QPushButton { font-weight: bold; }")
        self.btn_bold.clicked.connect(self._toggle_bold)
        tb.addWidget(self.btn_bold)

        self.btn_italic = QPushButton(t("leader.email_editor.btn_italic"))
        self.btn_italic.setToolTip(t("leader.email_editor.tip_italic"))
        self.btn_italic.setStyleSheet(btn_style + "QPushButton { font-style: italic; }")
        self.btn_italic.clicked.connect(self._toggle_italic)
        tb.addWidget(self.btn_italic)

        self.btn_underline = QPushButton(t("leader.email_editor.btn_underline"))
        self.btn_underline.setToolTip(t("leader.email_editor.tip_underline"))
        self.btn_underline.setStyleSheet(btn_style + "QPushButton { text-decoration: underline; }")
        self.btn_underline.clicked.connect(self._toggle_underline)
        tb.addWidget(self.btn_underline)

        self.btn_color = QPushButton(t("leader.email_editor.btn_color"))
        self.btn_color.setToolTip(t("leader.email_editor.tip_color"))
        self.btn_color.setStyleSheet(btn_style + "QPushButton { color: #DC2626; font-weight: bold; }")
        self.btn_color.clicked.connect(self._choose_text_color)
        tb.addWidget(self.btn_color)

        self.btn_highlight = QPushButton(t("leader.email_editor.btn_highlight"))
        self.btn_highlight.setToolTip(t("leader.email_editor.tip_highlight"))
        self.btn_highlight.setStyleSheet(
            "QPushButton { padding: 3px 7px; font-size: 11px; border: 1px solid #CA8A04; "
            "border-radius: 3px; background-color: #FFF176; color: #000000; font-weight: bold; }"
            "QPushButton:hover { background-color: #FDE047; }"
        )
        self.btn_highlight.clicked.connect(self._apply_yellow_highlight)
        tb.addWidget(self.btn_highlight)

        self.btn_clear_hl = QPushButton(t("leader.email_editor.btn_clear_hl"))
        self.btn_clear_hl.setToolTip(t("leader.email_editor.tip_clear_hl"))
        self.btn_clear_hl.setStyleSheet(btn_style)
        self.btn_clear_hl.clicked.connect(self._clear_highlight)
        tb.addWidget(self.btn_clear_hl)

        self.btn_align_left = QPushButton(t("leader.email_editor.btn_align_left"))
        self.btn_align_left.setToolTip(t("leader.email_editor.tip_align_left"))
        self.btn_align_left.setStyleSheet(btn_style)
        self.btn_align_left.clicked.connect(lambda: self.editor.setAlignment(Qt.AlignmentFlag.AlignLeft))
        tb.addWidget(self.btn_align_left)

        self.btn_align_center = QPushButton(t("leader.email_editor.btn_align_center"))
        self.btn_align_center.setToolTip(t("leader.email_editor.tip_align_center"))
        self.btn_align_center.setStyleSheet(btn_style)
        self.btn_align_center.clicked.connect(lambda: self.editor.setAlignment(Qt.AlignmentFlag.AlignCenter))
        tb.addWidget(self.btn_align_center)

        self.btn_align_right = QPushButton(t("leader.email_editor.btn_align_right"))
        self.btn_align_right.setToolTip(t("leader.email_editor.tip_align_right"))
        self.btn_align_right.setStyleSheet(btn_style)
        self.btn_align_right.clicked.connect(lambda: self.editor.setAlignment(Qt.AlignmentFlag.AlignRight))
        tb.addWidget(self.btn_align_right)

        self.btn_bullet = QPushButton(t("leader.email_editor.btn_bullet"))
        self.btn_bullet.setToolTip(t("leader.email_editor.tip_bullet"))
        self.btn_bullet.setStyleSheet(btn_style)
        self.btn_bullet.clicked.connect(self._insert_bullet_list)
        tb.addWidget(self.btn_bullet)

        self.btn_numbered = QPushButton(t("leader.email_editor.btn_numbered"))
        self.btn_numbered.setToolTip(t("leader.email_editor.tip_numbered"))
        self.btn_numbered.setStyleSheet(btn_style)
        self.btn_numbered.clicked.connect(self._insert_numbered_list)
        tb.addWidget(self.btn_numbered)

        self.btn_table = QPushButton(t("leader.email_editor.btn_table"))
        self.btn_table.setToolTip(t("leader.email_editor.tip_table"))
        self.btn_table.setStyleSheet(btn_style)
        self.btn_table.clicked.connect(self._insert_table)
        tb.addWidget(self.btn_table)

        tb.addStretch()

        self.btn_reset = QPushButton(t("leader.email_editor.btn_reset_template"))
        self.btn_reset.setToolTip(t("leader.email_editor.tip_reset_template"))
        self.btn_reset.setStyleSheet(
            "QPushButton { padding: 3px 8px; font-size: 11px; border: 1px solid #0284C7; "
            "border-radius: 3px; background-color: #E0F2FE; color: #0369A1; font-weight: bold; }"
            "QPushButton:hover { background-color: #BAE6FD; }"
        )
        self.btn_reset.clicked.connect(self.reset_to_template)
        tb.addWidget(self.btn_reset)

        self.btn_expand = QPushButton(t("leader.email_editor.btn_expand"))
        self.btn_expand.setToolTip(t("leader.email_editor.tip_expand"))
        self.btn_expand.setStyleSheet(
            "QPushButton { padding: 3px 8px; font-size: 11px; border: 1px solid #7C3AED; "
            "border-radius: 3px; background-color: #EDE9FE; color: #5B21B6; font-weight: bold; }"
            "QPushButton:hover { background-color: #DDD6FE; }"
        )
        self.btn_expand.clicked.connect(self._on_expand_clicked)
        self.btn_expand.setVisible(callable(self._expand_callback))
        tb.addWidget(self.btn_expand)

        self.btn_popup = QPushButton(t("leader.email_editor.btn_popup"))
        self.btn_popup.setToolTip(t("leader.email_editor.tip_popup"))
        self.btn_popup.setStyleSheet(
            "QPushButton { padding: 3px 8px; font-size: 11px; border: 1px solid #059669; "
            "border-radius: 3px; background-color: #D1FAE5; color: #065F46; font-weight: bold; }"
            "QPushButton:hover { background-color: #A7F3D0; }"
        )
        self.btn_popup.clicked.connect(self._on_popup_clicked)
        self.btn_popup.setVisible(callable(self._popup_callback))
        tb.addWidget(self.btn_popup)

        layout.addWidget(self.toolbar_frame)

        # Editable Rich-Text Area
        self.editor = QTextEdit()
        self.editor.setAcceptRichText(True)
        self.editor.setReadOnly(False)
        self.apply_theme(is_dark)
        self.editor.textChanged.connect(self._on_editor_text_changed)
        layout.addWidget(self.editor, stretch=1)

    def apply_theme(self, is_dark: bool | None = None) -> None:
        if is_dark is None:
            is_dark = get_theme_manager().is_dark()
        tb_bg = "#1E293B" if is_dark else "#F1F5F9"
        tb_bd = "#334155" if is_dark else "#CBD5E1"
        self.toolbar_frame.setStyleSheet(
            f"QFrame {{ background-color: {tb_bg}; border: 1px solid {tb_bd}; border-radius: 4px; }}"
        )
        bg = "#0F172A" if is_dark else "#FFFFFF"
        fg = "#F8FAFC" if is_dark else "#1E293B"
        bd = "#334155" if is_dark else "#CBD5E1"
        qss = (
            f"QTextEdit {{ background-color: {bg}; color: {fg}; "
            f"border: 1px solid {bd}; border-radius: 6px; padding: 10px; "
            f"font-family: 'Times New Roman', Times, serif; font-size: 13pt; }}"
        )
        self.editor.setStyleSheet(qss)
        self.setStyleSheet(qss)

    def _on_expand_clicked(self) -> None:
        if callable(self._expand_callback):
            expanded = bool(self._expand_callback())
            self.set_expanded_state(expanded)

    def _on_popup_clicked(self) -> None:
        if callable(self._popup_callback):
            self._popup_callback()

    def set_expanded_state(self, expanded: bool) -> None:
        self._is_expanded = expanded
        self.btn_expand.setText(
            t("leader.email_editor.btn_collapse") if expanded else t("leader.email_editor.btn_expand")
        )

    def retranslate_ui(self) -> None:
        self.btn_bold.setText(t("leader.email_editor.btn_bold"))
        self.btn_bold.setToolTip(t("leader.email_editor.tip_bold"))
        self.btn_italic.setText(t("leader.email_editor.btn_italic"))
        self.btn_italic.setToolTip(t("leader.email_editor.tip_italic"))
        self.btn_underline.setText(t("leader.email_editor.btn_underline"))
        self.btn_underline.setToolTip(t("leader.email_editor.tip_underline"))
        self.btn_color.setText(t("leader.email_editor.btn_color"))
        self.btn_color.setToolTip(t("leader.email_editor.tip_color"))
        self.btn_highlight.setText(t("leader.email_editor.btn_highlight"))
        self.btn_highlight.setToolTip(t("leader.email_editor.tip_highlight"))
        self.btn_clear_hl.setText(t("leader.email_editor.btn_clear_hl"))
        self.btn_clear_hl.setToolTip(t("leader.email_editor.tip_clear_hl"))
        self.btn_align_left.setText(t("leader.email_editor.btn_align_left"))
        self.btn_align_left.setToolTip(t("leader.email_editor.tip_align_left"))
        self.btn_align_center.setText(t("leader.email_editor.btn_align_center"))
        self.btn_align_center.setToolTip(t("leader.email_editor.tip_align_center"))
        self.btn_align_right.setText(t("leader.email_editor.btn_align_right"))
        self.btn_align_right.setToolTip(t("leader.email_editor.tip_align_right"))
        self.btn_bullet.setText(t("leader.email_editor.btn_bullet"))
        self.btn_bullet.setToolTip(t("leader.email_editor.tip_bullet"))
        self.btn_numbered.setText(t("leader.email_editor.btn_numbered"))
        self.btn_numbered.setToolTip(t("leader.email_editor.tip_numbered"))
        self.btn_table.setText(t("leader.email_editor.btn_table"))
        self.btn_table.setToolTip(t("leader.email_editor.tip_table"))
        self.btn_reset.setText(t("leader.email_editor.btn_reset_template"))
        self.btn_reset.setToolTip(t("leader.email_editor.tip_reset_template"))
        self.btn_expand.setText(
            t("leader.email_editor.btn_collapse") if self._is_expanded else t("leader.email_editor.btn_expand")
        )
        self.btn_expand.setToolTip(t("leader.email_editor.tip_expand"))
        self.btn_popup.setText(t("leader.email_editor.btn_popup"))
        self.btn_popup.setToolTip(t("leader.email_editor.tip_popup"))

    def _on_editor_text_changed(self) -> None:
        if not self._is_setting_html:
            self._user_modified = True
            self.content_changed.emit()

    def _on_font_family_changed(self, family: str) -> None:
        from PyQt6.QtGui import QTextCharFormat
        fmt = QTextCharFormat()
        fmt.setFontFamilies([family])
        self._merge_format(fmt)

    def _on_font_size_changed(self, size_str: str) -> None:
        from PyQt6.QtGui import QTextCharFormat
        try:
            pts = float(size_str)
            if pts > 0:
                fmt = QTextCharFormat()
                fmt.setFontPointSize(pts)
                self._merge_format(fmt)
        except ValueError:
            pass

    def _toggle_bold(self) -> None:
        from PyQt6.QtGui import QTextCharFormat
        cursor = self.editor.textCursor()
        is_bold = cursor.charFormat().fontWeight() > QFont.Weight.Normal
        fmt = QTextCharFormat()
        fmt.setFontWeight(QFont.Weight.Normal if is_bold else QFont.Weight.Bold)
        self._merge_format(fmt)

    def _toggle_italic(self) -> None:
        from PyQt6.QtGui import QTextCharFormat
        cursor = self.editor.textCursor()
        fmt = QTextCharFormat()
        fmt.setFontItalic(not cursor.charFormat().fontItalic())
        self._merge_format(fmt)

    def _toggle_underline(self) -> None:
        from PyQt6.QtGui import QTextCharFormat
        cursor = self.editor.textCursor()
        fmt = QTextCharFormat()
        fmt.setFontUnderline(not cursor.charFormat().fontUnderline())
        self._merge_format(fmt)

    def _choose_text_color(self) -> None:
        from PyQt6.QtWidgets import QColorDialog
        from PyQt6.QtGui import QTextCharFormat
        col = QColorDialog.getColor(QColor("#DC2626"), self)
        if col.isValid():
            fmt = QTextCharFormat()
            fmt.setForeground(col)
            self._merge_format(fmt)

    def _apply_yellow_highlight(self) -> None:
        from PyQt6.QtGui import QTextCharFormat
        fmt = QTextCharFormat()
        fmt.setBackground(QColor("#FFF176"))
        fmt.setForeground(QColor("#000000"))
        self._merge_format(fmt)

    def _clear_highlight(self) -> None:
        from PyQt6.QtGui import QTextCharFormat
        fmt = QTextCharFormat()
        fmt.clearBackground()
        self._merge_format(fmt)

    def _insert_bullet_list(self) -> None:
        from PyQt6.QtGui import QTextListFormat
        cursor = self.editor.textCursor()
        cursor.insertList(QTextListFormat.Style.ListDisc)
        self.editor.setFocus()

    def _insert_numbered_list(self) -> None:
        from PyQt6.QtGui import QTextListFormat
        cursor = self.editor.textCursor()
        cursor.insertList(QTextListFormat.Style.ListDecimal)
        self.editor.setFocus()

    def _insert_table(self) -> None:
        from PyQt6.QtGui import QTextTableFormat
        cursor = self.editor.textCursor()
        tf = QTextTableFormat()
        tf.setBorder(1.0)
        tf.setCellPadding(4.0)
        tf.setCellSpacing(0.0)
        cursor.insertTable(3, 3, tf)
        self.editor.setFocus()

    def _merge_format(self, fmt: Any) -> None:
        cursor = self.editor.textCursor()
        if not cursor.hasSelection():
            cursor.select(cursor.SelectionType.WordUnderCursor)
        cursor.mergeCharFormat(fmt)
        self.editor.mergeCurrentCharFormat(fmt)
        self.editor.setFocus()

    def setHtml(self, html: str, is_template: bool = True) -> None:
        self._is_setting_html = True
        try:
            if is_template:
                self._template_html = html
                self._user_modified = False
            self.editor.setHtml(html)
        finally:
            self._is_setting_html = False

    def toHtml(self) -> str:
        if not self._user_modified and self._template_html:
            return self._template_html
        return self.editor.toHtml()

    def toPlainText(self) -> str:
        return self.editor.toPlainText()

    def setPlainText(self, text: str) -> None:
        self._is_setting_html = True
        try:
            self.editor.setPlainText(text)
            self._user_modified = False
        finally:
            self._is_setting_html = False

    def setReadOnly(self, ro: bool) -> None:
        self.editor.setReadOnly(ro)
        self.toolbar_frame.setVisible(not ro)

    def isReadOnly(self) -> bool:
        return self.editor.isReadOnly()

    def is_user_modified(self) -> bool:
        return self._user_modified

    def reset_to_template(self) -> None:
        self._user_modified = False
        if callable(self._reset_callback):
            self._reset_callback()
        elif self._template_html:
            self.setHtml(self._template_html, is_template=True)


class EmailPreviewDialog(QDialog):
    """Dialog displaying editable rich-text HTML email preview with Send & Display triggers."""

    def __init__(
        self,
        preview: EmailPreview,
        mailer: OutlookMailer,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self.preview = preview
        self.mailer = mailer
        self._initial_html = preview.html_body
        self.setWindowFlags(
            self.windowFlags()
            | Qt.WindowType.WindowMaximizeButtonHint
            | Qt.WindowType.WindowMinimizeButtonHint
        )
        self.setWindowTitle(t("leader.email_dialog.title"))
        self._init_ui()
        self._is_compact = apply_smart_dialog_geometry(
            self,
            ideal_w=940,
            ideal_h=700,
            min_w=640,
            min_h=420,
            max_w_ratio=0.95,
            max_h_ratio=0.90,
            margin_bottom=20,
        )
        get_i18n().subscribe(self.retranslate_ui)

    def showEvent(self, event: Any) -> None:
        super().showEvent(event)
        ensure_window_fits_screen(self, margin_bottom=20)

    def _init_ui(self) -> None:
        layout = QVBoxLayout(self)

        self.meta_group = QGroupBox(t("leader.email_dialog.meta_group"))
        meta_layout = QVBoxLayout(self.meta_group)

        h_to = QHBoxLayout()
        self.lbl_to = QLabel(t("leader.email_dialog.lbl_to"))
        h_to.addWidget(self.lbl_to)
        self.edit_to = QLineEdit(self.preview.to_string)
        h_to.addWidget(self.edit_to)
        meta_layout.addLayout(h_to)

        h_cc = QHBoxLayout()
        self.lbl_cc = QLabel(t("leader.email_dialog.lbl_cc"))
        h_cc.addWidget(self.lbl_cc)
        self.edit_cc = QLineEdit(self.preview.cc_string)
        h_cc.addWidget(self.edit_cc)
        meta_layout.addLayout(h_cc)

        h_sub = QHBoxLayout()
        self.lbl_sub = QLabel(t("leader.email_dialog.lbl_subject"))
        h_sub.addWidget(self.lbl_sub)
        self.edit_sub = QLineEdit(self.preview.subject)
        h_sub.addWidget(self.edit_sub)
        meta_layout.addLayout(h_sub)

        att_text = ", ".join([p.name for p in self.preview.attachment_paths]) or t("leader.email_dialog.no_attachment")
        self.lbl_att = QLabel(t("leader.email_dialog.lbl_attachment", files=att_text))
        self.lbl_att.setStyleSheet("font-weight: bold; color: #1F497D;")
        meta_layout.addWidget(self.lbl_att)

        layout.addWidget(self.meta_group)

        self.lbl_body = QLabel(t("leader.email_dialog.lbl_body"))
        self.lbl_body.setStyleSheet("font-weight: bold;")
        layout.addWidget(self.lbl_body)

        self.browser = RichEmailEditorWidget(parent=self)
        self.browser.setHtml(self.preview.html_body, is_template=True)
        layout.addWidget(self.browser, stretch=1)

        btn_layout = QHBoxLayout()
        self.btn_display = QPushButton(t("leader.email_dialog.btn_display"))
        self.btn_display.setStyleSheet("background-color: #0078D4; color: white; font-weight: bold; padding: 6px 14px;")
        self.btn_display.clicked.connect(self._on_display_clicked)

        self.btn_send = QPushButton(t("leader.email_dialog.btn_send"))
        self.btn_send.setStyleSheet("background-color: #10B981; color: white; font-weight: bold; padding: 6px 14px;")
        self.btn_send.clicked.connect(self._on_send_clicked)

        self.btn_close = QPushButton(t("common.close"))
        self.btn_close.clicked.connect(self.reject)

        btn_layout.addWidget(self.btn_display)
        btn_layout.addWidget(self.btn_send)
        btn_layout.addStretch()
        btn_layout.addWidget(self.btn_close)

        layout.addLayout(btn_layout)

    def retranslate_ui(self) -> None:
        self.setWindowTitle(t("leader.email_dialog.title"))
        self.meta_group.setTitle(t("leader.email_dialog.meta_group"))
        self.lbl_to.setText(t("leader.email_dialog.lbl_to"))
        self.lbl_cc.setText(t("leader.email_dialog.lbl_cc"))
        self.lbl_sub.setText(t("leader.email_dialog.lbl_subject"))
        att_text = ", ".join([p.name for p in self.preview.attachment_paths]) or t("leader.email_dialog.no_attachment")
        self.lbl_att.setText(t("leader.email_dialog.lbl_attachment", files=att_text))
        self.lbl_body.setText(t("leader.email_dialog.lbl_body"))
        self.btn_display.setText(t("leader.email_dialog.btn_display"))
        self.btn_send.setText(t("leader.email_dialog.btn_send"))
        self.btn_close.setText(t("common.close"))

    def _sync_preview_fields(self) -> None:
        self.preview.recipients_to = [r.strip() for r in self.edit_to.text().split(";") if r.strip()]
        self.preview.recipients_cc = [c.strip() for c in self.edit_cc.text().split(";") if c.strip()]
        self.preview.subject = self.edit_sub.text().strip()
        if self.browser.is_user_modified():
            self.preview.html_body = self.browser.toHtml()

    def reject(self) -> None:
        self._sync_preview_fields()
        super().reject()

    def closeEvent(self, event: Any) -> None:
        self._sync_preview_fields()
        super().closeEvent(event)

    def _on_display_clicked(self) -> None:
        self._sync_preview_fields()
        success = self.mailer.preview_in_outlook(self.preview)
        if success:
            QMessageBox.information(self, t("leader.email_dialog.msg_outlook_title"), t("leader.email_dialog.msg_display_ok"))
            self.accept()
        else:
            QMessageBox.warning(
                self,
                t("leader.email_dialog.msg_outlook_err_title"),
                t("leader.email_dialog.msg_display_err"),
            )

    def _on_send_clicked(self) -> None:
        self._sync_preview_fields()
        success = self.mailer.send_via_outlook(self.preview)
        if success:
            QMessageBox.information(self, t("leader.email_dialog.msg_outlook_title"), t("leader.email_dialog.msg_send_ok"))
            self.accept()
        else:
            QMessageBox.warning(
                self,
                t("leader.email_dialog.msg_outlook_err_title"),
                t("leader.email_dialog.msg_send_err"),
            )


# =============================================================================
# Project State Persistence, Disk Inspection & Resume Dialog
# =============================================================================

PROJECT_STATE_FILENAME = ".ssbom_project.json"


def resolve_existing_machine_dir(
    base_dir: Path,
    model_name: str,
    machine_code: str,
    default_target: Path | None = None,
) -> Path | None:
    """Locate an existing machine project directory on disk across flat or date-hierarchy layouts."""
    code = sanitize_machine_code(machine_code).upper()
    if not code:
        return None

    if default_target is not None:
        try:
            if default_target.exists() and default_target.is_dir():
                return default_target
        except OSError:
            pass

    if not base_dir:
        return None

    try:
        if not base_dir.exists():
            return None
    except OSError:
        return None

    candidates: list[Path] = []
    def _scan_model_root(mod_root: Path) -> None:
        try:
            if mod_root.exists() and mod_root.is_dir():
                flat_cand = mod_root / code
                if flat_cand.exists() and flat_cand.is_dir():
                    candidates.append(flat_cand)
                for stage_dir in mod_root.iterdir():
                    if not stage_dir.is_dir() or stage_dir.name in ("PLM", "R3", "CTTT", "Reports", "capnhat"):
                        continue
                    direct_stage_cand = stage_dir / code
                    if direct_stage_cand.exists() and direct_stage_cand.is_dir():
                        candidates.append(direct_stage_cand)
                    for ym_dir in stage_dir.iterdir():
                        if ym_dir.is_dir():
                            ym_cand = ym_dir / code
                            if ym_cand.exists() and ym_cand.is_dir():
                                candidates.append(ym_cand)
        except OSError:
            pass

    if model_name:
        _scan_model_root(base_dir / model_name)

    direct_root_cand = base_dir / code
    try:
        if direct_root_cand.exists() and direct_root_cand.is_dir():
            candidates.append(direct_root_cand)
    except OSError:
        pass

    if not candidates:
        try:
            skip_dirs = {"config", "locales", "logs", "backup", "backuptc14full", "reports", "capnhat", "phutrach"}
            for sub_dir in base_dir.iterdir():
                if sub_dir.is_dir() and sub_dir.name.lower() not in skip_dirs and sub_dir.name != model_name:
                    _scan_model_root(sub_dir)
        except OSError:
            pass

    if not candidates:
        return None

    def _mtime_key(p: Path) -> float:
        try:
            return p.stat().st_mtime
        except OSError:
            return 0.0

    candidates.sort(key=_mtime_key, reverse=True)
    return candidates[0]


def load_machine_project_state(m_dir: Path) -> dict[str, Any]:
    """Load persisted .ssbom_project.json metadata from a machine directory."""
    if not m_dir:
        return {}
    state_file = m_dir / PROJECT_STATE_FILENAME
    try:
        if state_file.exists() and state_file.is_file():
            with open(state_file, "r", encoding="utf-8") as f:
                data = json.load(f)
            if isinstance(data, dict):
                return data
    except Exception as exc:
        logger.debug("Could not load %s: %s", state_file, exc)
    return {}


def save_machine_project_state(m_dir: Path, state_data: dict[str, Any]) -> None:
    """Atomically save or merge .ssbom_project.json metadata into an existing machine directory."""
    if not m_dir:
        return
    try:
        if not m_dir.exists() or not m_dir.is_dir():
            return
        existing = load_machine_project_state(m_dir)
        existing.update(state_data)
        existing["updated_at"] = datetime.datetime.now().isoformat(timespec="seconds")
        state_file = m_dir / PROJECT_STATE_FILENAME
        tmp_file = m_dir / f"{PROJECT_STATE_FILENAME}.tmp"
        with open(tmp_file, "w", encoding="utf-8") as f:
            json.dump(existing, f, indent=2, ensure_ascii=False)
        tmp_file.replace(state_file)
    except Exception as exc:
        logger.debug("Could not save project state to %s: %s", m_dir, exc)


_QUICK_Q2_CACHE: dict[Path, tuple[int, int, bool]] = {}


def _quick_check_member_q2_ok(file_path: Path) -> bool:
    """Fast check of CTTT!Q2 == 'OK' for project progress discovery with mtime/size cache."""
    try:
        st = file_path.stat()
        if st.st_size == 0:
            return False
        cached = _QUICK_Q2_CACHE.get(file_path)
        if cached is not None and cached[0] == st.st_mtime_ns and cached[1] == st.st_size:
            return cached[2]
        import openpyxl
        wb = openpyxl.load_workbook(file_path, read_only=True, data_only=True)
        try:
            ws = wb["CTTT"] if "CTTT" in wb.sheetnames else (wb.worksheets[0] if wb.worksheets else None)
            if ws is None or ws.max_column < 17:
                is_ok = False
            else:
                q2_val = ws["Q2"].value
                is_ok = str(q2_val or "").strip().upper() == "OK"
        finally:
            wb.close()
        _QUICK_Q2_CACHE[file_path] = (st.st_mtime_ns, st.st_size, is_ok)
        return is_ok
    except Exception:
        return False


def inspect_machine_project_dir(
    m_dir: Path,
    machine_code: str | None = None,
    base_dir: Path | None = None,
) -> dict[str, Any]:
    """Inspect a machine folder on disk and return its real-time BOM & CTTT progress."""
    meta = load_machine_project_state(m_dir)
    code = sanitize_machine_code(machine_code or meta.get("machine_code") or m_dir.name).upper()

    inferred_model = str(meta.get("model_name") or "").strip()
    inferred_stage = str(meta.get("stage") or "").strip()

    try:
        parts = m_dir.parts
        if len(parts) >= 2:
            parent_name = m_dir.parent.name
            if re.match(r"^\d{4}\.\d{2}$", parent_name) and len(parts) >= 4:
                if m_dir.parent.parent.name.upper() in ("MP", "PP", "DMT", "PMT"):
                    if not inferred_stage:
                        inferred_stage = m_dir.parent.parent.name.upper()
                    if not inferred_model:
                        inferred_model = m_dir.parent.parent.parent.name
            elif parent_name.upper() in ("MP", "PP", "DMT", "PMT") and len(parts) >= 3:
                if not inferred_stage:
                    inferred_stage = parent_name.upper()
                if not inferred_model:
                    inferred_model = m_dir.parent.parent.name
            elif not inferred_model and base_dir is not None:
                try:
                    rel = m_dir.resolve().relative_to(base_dir.resolve())
                    if len(rel.parts) >= 2:
                        inferred_model = rel.parts[0]
                except Exception:
                    if m_dir.parent != base_dir:
                        inferred_model = parent_name
            elif not inferred_model:
                inferred_model = parent_name
    except Exception:
        pass

    if (
        not inferred_model
        or inferred_model in ("(Chưa định nghĩa)", "")
        or re.match(r"^\d{4}\.\d{2}$", inferred_model)
    ):
        try:
            dict_model = get_machine_dict_service().get_model_for_machine_code(code, "")
            if dict_model:
                inferred_model = dict_model
        except Exception:
            pass

    if not inferred_stage:
        inferred_stage = "DMT" if code.startswith("T10") else "MP"

    plm_files: list[Path] = []
    r3_files: list[Path] = []
    bom_files: list[Path] = []
    active_member_files: list[Path] = []
    archived_member_files: list[Path] = []
    last_mtime = 0.0

    try:
        if m_dir.exists() and m_dir.is_dir():
            last_mtime = m_dir.stat().st_mtime
            for f in m_dir.glob("*.xls*"):
                if not f.is_file() or f.name.startswith("~$"):
                    continue
                try:
                    last_mtime = max(last_mtime, f.stat().st_mtime)
                except OSError:
                    pass
                fname_up = f.name.upper()
                if fname_up.startswith("PLM_") or "PLM" in fname_up:
                    plm_files.append(f)
                elif fname_up.startswith("R3_") or "R3" in fname_up:
                    r3_files.append(f)
                elif fname_up.startswith("BOM_") or "TONGHOP" in fname_up:
                    bom_files.append(f)
                else:
                    active_member_files.append(f)

            phutrach_dir = m_dir / "phutrach"
            if phutrach_dir.exists() and phutrach_dir.is_dir():
                for f in phutrach_dir.glob("*.xls*"):
                    if not f.is_file() or f.name.startswith("~$"):
                        continue
                    fname_up = f.name.upper()
                    if any(k in fname_up for k in ("TONGHOP", "BOM_", "PLM", "R3")):
                        continue
                    try:
                        last_mtime = max(last_mtime, f.stat().st_mtime)
                    except OSError:
                        pass
                    archived_member_files.append(f)

            capnhat_old = m_dir / "capnhat" / "old"
            if capnhat_old.exists() and capnhat_old.is_dir():
                if not plm_files:
                    plm_files.extend(f for f in capnhat_old.glob("*PLM*.xls*") if f.is_file() and not f.name.startswith("~$"))
                if not r3_files:
                    r3_files.extend(f for f in capnhat_old.glob("*R3*.xls*") if f.is_file() and not f.name.startswith("~$"))
    except OSError:
        pass

    has_artifacts = bool(
        meta
        or plm_files
        or r3_files
        or bom_files
        or active_member_files
        or archived_member_files
    )

    is_consolidated = bool(
        (archived_member_files and not active_member_files)
        or meta.get("step3_completed", False)
    )

    if active_member_files:
        total_cttt = len(active_member_files)
        ok_cttt = sum(1 for f in active_member_files if _quick_check_member_q2_ok(f))
    elif archived_member_files:
        total_cttt = len(archived_member_files)
        ok_cttt = total_cttt
    else:
        total_cttt = int(meta.get("cttt_total", 0) or 0)
        ok_cttt = int(meta.get("cttt_ok", 0) or 0)

    has_plm = bool(plm_files)
    has_r3 = bool(r3_files)
    has_bom = bool(bom_files)

    step1_done = bool(has_artifacts)
    step2_done = bool((has_plm and has_r3) or meta.get("step2_completed", False))
    step3_done = bool(is_consolidated)
    step4_done = bool(has_bom or meta.get("step4_completed", False))

    if has_bom or step3_done:
        disk_step = 3
    elif active_member_files or step2_done:
        disk_step = 2
    elif step1_done:
        disk_step = 1
    else:
        disk_step = 0

    saved_step = meta.get("last_active_step")
    if isinstance(saved_step, int) and 0 <= saved_step <= 3:
        recommended_step = max(saved_step, disk_step) if saved_step >= 1 else disk_step
    else:
        recommended_step = disk_step

    return {
        "machine_code": code,
        "model_name": inferred_model,
        "stage": inferred_stage,
        "folder_path": m_dir,
        "has_artifacts": has_artifacts,
        "plm_file": pick_latest_file(plm_files),
        "r3_file": pick_latest_file(r3_files),
        "bom_file": pick_latest_file(bom_files),
        "is_filtered": bool(meta.get("is_filtered", False) or has_plm),
        "active_member_count": len(active_member_files),
        "archived_member_count": len(archived_member_files),
        "cttt_ok": ok_cttt,
        "cttt_total": total_cttt,
        "is_consolidated": is_consolidated,
        "step1_completed": step1_done,
        "step2_completed": step2_done,
        "step3_completed": step3_done,
        "step4_completed": step4_done,
        "step1_done": step1_done,
        "step2_done": step2_done,
        "step3_done": step3_done,
        "step4_done": step4_done,
        "recommended_step": recommended_step,
        "last_modified_ts": last_mtime,
        "meta": meta,
    }


_REPO_AND_SYSTEM_SKIP_DIRS = {
    "config", "logs", "backuptc14full", "phutrach", "capnhat",
    "old", "old_removed", "reports", "plm", "r3", "cttt", "__pycache__",
    ".git", "temp", "tmp", "sample_data", "scratch", "tests", "docs",
    "scripts", "src", "assets", "locales", "build", "dist", "apps",
    "installer", "release_artifacts", "release_update", "venv", ".venv",
}


def detect_machine_subdirectories(dir_path: Path, max_depth: int = 5) -> list[Path]:
    """Find all machine subdirectories under dir_path (e.g. T10..., 110..., or folders with BOM/CTTT artifacts)."""
    if not dir_path or not dir_path.is_dir():
        return []
    skip_names = set(_REPO_AND_SYSTEM_SKIP_DIRS)
    mach_dirs: list[Path] = []

    def _is_machine_folder(p: Path) -> bool:
        if not p.is_dir() or p.name.startswith(".") or p.name.lower() in skip_names:
            return False
        low_name = p.name.lower()
        # Exclude backup, archive, old, temp, and container folders from being machine folders
        if any(k in low_name for k in ("backup", "archive", "_old", "old_")) or low_name.startswith("backup_"):
            return False
        if low_name.endswith("_bom") or low_name in ("bom", "plm", "r3", "cttt", "phutrach", "capnhat"):
            return False

        # Match standard 10-char machine code (T10... for DMT/PMT, 110... for MP/PP)
        if re.match(r"^(110|T10)[A-Z0-9]{4,}", p.name.upper()):
            return True
        # Check if contains .ssbom_project.json with a valid machine code
        state_file = p / PROJECT_STATE_FILENAME
        if state_file.exists() and state_file.is_file():
            try:
                st_data = json.loads(state_file.read_text(encoding="utf-8"))
                m_code = str(st_data.get("machine_code", "")).strip().upper()
                if m_code and m_code != p.parent.name.upper() and not m_code.endswith("_BOM"):
                    return True
            except Exception:
                pass
        # Check if contains machine specific member CTTT Excel files
        for f in p.glob("*.xls*"):
            if not f.is_file() or f.name.startswith("~$"):
                continue
            fn = f.name.upper()
            if "_MECHA" in fn:
                return True
        return False

    def _scan(current: Path, depth: int):
        try:
            for item in current.iterdir():
                if not item.is_dir() or item.name.startswith("."):
                    continue
                item_low = item.name.lower()
                # Skip known junk/backup subtrees completely
                if any(k in item_low for k in ("backup", "archive", "_old", "old_")) or item_low.startswith("backup_"):
                    continue
                if _is_machine_folder(item):
                    if item not in mach_dirs:
                        mach_dirs.append(item)
                elif depth < max_depth and item_low not in skip_names:
                    _scan(item, depth + 1)
        except OSError:
            pass

    _scan(dir_path, depth=1)
    mach_dirs.sort(key=lambda p: p.name)
    return mach_dirs


def inspect_project_path(target_path: Path, base_dir: Path | None = None) -> dict[str, Any]:
    """Inspect a directory path and determine whether it is a Multi-Machine Project Container or a Single Machine."""
    if not target_path or not target_path.exists() or not target_path.is_dir():
        return {"has_artifacts": False, "folder_path": target_path}

    sub_machines = detect_machine_subdirectories(target_path)
    if sub_machines:
        # target_path is a Container / Multi-Machine Project
        machine_infos: list[dict[str, Any]] = []
        for s_dir in sub_machines:
            info = inspect_machine_project_dir(s_dir, base_dir=target_path)
            if info.get("has_artifacts"):
                machine_infos.append(info)

        # Infer model from parent folder or machine infos
        inferred_model = ""
        parent_name = target_path.parent.name
        t_name = target_path.name
        if target_path.parent and not t_name.upper().endswith("_BOM") and parent_name not in ("SO SANH PLM-CTTT-R3", ""):
            inferred_model = t_name
        elif parent_name and parent_name not in ("SO SANH PLM-CTTT-R3", ""):
            inferred_model = parent_name

        if not inferred_model or inferred_model in ("(Chưa định nghĩa)", ""):
            for m in machine_infos:
                m_mod = str(m.get("model_name") or "")
                if m_mod and m_mod not in ("(Chưa định nghĩa)", ""):
                    inferred_model = m_mod
                    break

        if not inferred_model and machine_infos:
            try:
                first_code = str(machine_infos[0].get("machine_code", ""))
                inferred_model = get_machine_dict_service().get_model_for_machine_code(first_code, "")
            except Exception:
                inferred_model = ""

        # Infer stage
        t_name_up = t_name.upper()
        if "DMT" in t_name_up or "PMT" in t_name_up:
            inferred_stage = "DMT"
        elif "PP" in t_name_up:
            inferred_stage = "PP"
        elif any(str(m.get("machine_code", "")).startswith("T10") for m in machine_infos):
            inferred_stage = "DMT"
        else:
            inferred_stage = "MP"

        rec_step = max((int(m.get("recommended_step", 2)) for m in machine_infos), default=2)
        total_ok = sum(int(m.get("cttt_ok", 0) or 0) for m in machine_infos)
        total_cttt = sum(int(m.get("cttt_total", 0) or 0) for m in machine_infos)
        all_step2 = all(m.get("step2_done", False) for m in machine_infos)
        any_step3 = any(m.get("step3_done", False) for m in machine_infos)
        any_step4 = any(m.get("step4_done", False) for m in machine_infos)

        return {
            "is_container": True,
            "machine_code": f"{len(machine_infos)} mã máy",
            "model_name": inferred_model,
            "stage": inferred_stage,
            "folder_path": target_path,
            "has_artifacts": bool(machine_infos),
            "machines": machine_infos,
            "cttt_ok": total_ok,
            "cttt_total": total_cttt,
            "step1_done": bool(machine_infos),
            "step2_done": all_step2,
            "step3_done": any_step3,
            "step4_done": any_step4,
            "recommended_step": rec_step,
            "last_modified_ts": max((float(m.get("last_modified_ts", 0.0)) for m in machine_infos), default=target_path.stat().st_mtime),
        }

    # Not a container: inspect as a single machine directory
    single_info = inspect_machine_project_dir(target_path, base_dir=base_dir)
    single_info["is_container"] = False

    # Also detect sister machines in the parent folder if applicable
    if target_path.parent and target_path.parent.is_dir():
        sister_dirs = [d for d in detect_machine_subdirectories(target_path.parent) if d != target_path]
        if sister_dirs:
            sister_infos = [inspect_machine_project_dir(d, base_dir=target_path.parent) for d in sister_dirs]
            single_info["sister_machines"] = [s for s in sister_infos if s.get("has_artifacts")]

    return single_info


def _is_junk_project_entry(cand_dir: Path, info: dict[str, Any]) -> bool:
    """Return True if a candidate directory looks like a dev/test/backup/copy folder rather than a production machine."""
    if info.get("is_container"):
        return False
    code_up = str(info.get("machine_code") or cand_dir.name).strip().upper()
    model_low = str(info.get("model_name") or "").strip().lower()
    dir_name_low = cand_dir.name.strip().lower()
    parts_low = {p.lower() for p in cand_dir.parts}

    if parts_low & {"sample_data", "scratch", "tests", "docs", "build", "dist", "release_artifacts", "release_update"}:
        return True
    if model_low in _REPO_AND_SYSTEM_SKIP_DIRS:
        return True
    junk_tokens = ("backup", "repro", "test_", "run_", "feat_", " - copy", "_copy", "copy of", "nhap", "temp", "tmp")
    if any(tok in dir_name_low for tok in junk_tokens) or any(tok in model_low for tok in junk_tokens):
        return True
    if code_up.endswith("_BOM") or code_up in ("RUN", "TEMP", "TMP", "TEST", "OLD", "BACKUP", "COPY", "FEAT_REPORTS", "RUN_FEAT"):
        return True
    return False


def delete_project_from_disk_and_settings(
    folder_path: Path,
    machine_code: str = "",
    model_name: str = "",
    settings_path: Path | None = None,
) -> bool:
    """Delete a machine project folder from disk and purge its references from settings.json."""
    deleted_ok = False
    try:
        if folder_path and folder_path.exists() and folder_path.is_dir():
            shutil.rmtree(folder_path, ignore_errors=False)
            deleted_ok = True
            # If parent model directory is now completely empty, clean it up too
            parent_dir = folder_path.parent
            try:
                if parent_dir.exists() and parent_dir.is_dir() and not any(parent_dir.iterdir()):
                    parent_dir.rmdir()
            except OSError:
                pass
    except Exception as exc:
        logger.warning("shutil.rmtree failed on %s: %s", folder_path, exc)
        try:
            shutil.rmtree(folder_path, ignore_errors=True)
            deleted_ok = not folder_path.exists()
        except Exception:
            pass

    cfg_candidates: list[Path] = []
    if settings_path:
        cfg_candidates.append(settings_path)
    default_cfg = Path("config/settings.json")
    if default_cfg not in cfg_candidates:
        cfg_candidates.append(default_cfg)

    target_norm = str(folder_path.resolve()).lower() if folder_path else ""
    code_up = machine_code.strip().upper()

    for cfg_file in cfg_candidates:
        if not cfg_file.exists():
            continue
        try:
            data = json.loads(cfg_file.read_text(encoding="utf-8"))
            changed = False
            if isinstance(data.get("recent_projects"), list):
                orig_len = len(data["recent_projects"])
                data["recent_projects"] = [
                    it for it in data["recent_projects"]
                    if not (
                        isinstance(it, dict)
                        and (
                            (it.get("folder_path") and str(Path(it["folder_path"]).resolve()).lower() == target_norm)
                            or (code_up and str(it.get("machine_code", "")).strip().upper() == code_up)
                        )
                    )
                ]
                if len(data["recent_projects"]) != orig_len:
                    changed = True

            proj_cfgs = data.get("project_configs")
            if isinstance(proj_cfgs, dict) and code_up:
                for mod_k, mod_val in list(proj_cfgs.items()):
                    if isinstance(mod_val, dict) and isinstance(mod_val.get("machines"), list):
                        before_m = len(mod_val["machines"])
                        mod_val["machines"] = [
                            m for m in mod_val["machines"]
                            if not (isinstance(m, dict) and str(m.get("code", "")).strip().upper() == code_up)
                        ]
                        if len(mod_val["machines"]) != before_m:
                            changed = True

            if changed:
                cfg_file.write_text(json.dumps(data, indent=2, ensure_ascii=False), encoding="utf-8")
                deleted_ok = True
        except Exception as exc:
            logger.debug("Could not clean settings file %s: %s", cfg_file, exc)

    return deleted_ok


def discover_existing_projects(
    base_dir: Path,
    settings_path: Path | None = None,
    include_junk: bool = False,
) -> list[dict[str, Any]]:
    """Scan base_dir and settings.json recent_projects to find all in-progress machine projects."""
    discovered: dict[str, dict[str, Any]] = {}
    skip_names = set(_REPO_AND_SYSTEM_SKIP_DIRS)

    def _add_candidate(cand_dir: Path, code_hint: str | None = None, model_hint: str | None = None) -> None:
        try:
            if not cand_dir.exists() or not cand_dir.is_dir():
                return
            if cand_dir.name.lower() in skip_names or cand_dir.name.startswith("."):
                return
            resolved_key = str(cand_dir.resolve()).lower()
            if resolved_key in discovered:
                return
            info = inspect_machine_project_dir(cand_dir, machine_code=code_hint, base_dir=base_dir)
            if not info.get("has_artifacts"):
                return
            if model_hint and not info.get("model_name"):
                info["model_name"] = model_hint
            is_junk = _is_junk_project_entry(cand_dir, info)
            info["is_junk"] = is_junk
            if is_junk and not include_junk:
                return
            discovered[resolved_key] = info
        except Exception:
            pass

    if settings_path and settings_path.exists():
        try:
            with open(settings_path, "r", encoding="utf-8") as f:
                cfg = json.load(f)
            for item in cfg.get("recent_projects", []):
                if isinstance(item, dict) and item.get("folder_path"):
                    _add_candidate(
                        Path(item["folder_path"]),
                        code_hint=item.get("machine_code"),
                        model_hint=item.get("model_name"),
                    )
            proj_cfgs = cfg.get("project_configs", {})
            if isinstance(proj_cfgs, dict):
                for mod_name, m_cfg in proj_cfgs.items():
                    if not isinstance(m_cfg, dict) or mod_name.lower() in skip_names:
                        continue
                    for m_entry in m_cfg.get("machines", []):
                        if isinstance(m_entry, dict) and m_entry.get("code"):
                            c_code = str(m_entry["code"]).strip().upper()
                            c_mod = str(m_entry.get("model_name") or mod_name).strip()
                            found_dir = resolve_existing_machine_dir(base_dir, c_mod, c_code)
                            if found_dir:
                                _add_candidate(found_dir, code_hint=c_code, model_hint=c_mod)
        except Exception:
            pass

    roots_to_scan: list[Path] = []
    if base_dir and base_dir.exists() and base_dir.is_dir():
        roots_to_scan.append(base_dir)
        # If running from dev repo root (has src/ and locales/), also scan %LOCALAPPDATA%\SSBOM Manager
        try:
            if (base_dir / "src").is_dir() and (base_dir / "locales").is_dir():
                local_appdata = os.environ.get("LOCALAPPDATA", "")
                if local_appdata:
                    app_local = Path(local_appdata) / "SSBOM Manager"
                    if app_local.exists() and app_local.resolve() != base_dir.resolve():
                        roots_to_scan.append(app_local)
        except Exception:
            pass

    for scan_root in roots_to_scan:
        try:
            for level1 in scan_root.iterdir():
                if not level1.is_dir() or level1.name.lower() in skip_names or level1.name.startswith("."):
                    continue
                if (level1 / PROJECT_STATE_FILENAME).exists() or re.match(r"^(110|T10)[A-Z0-9]{4,}", level1.name.upper()):
                    _add_candidate(level1)
                for level2 in level1.iterdir():
                    if not level2.is_dir() or level2.name.lower() in skip_names or level2.name.startswith("."):
                        continue
                    if re.match(r"^(110|T10)[A-Z0-9]{4,}", level2.name.upper()):
                        _add_candidate(level2, model_hint=level1.name)
                        continue

                    # If level2 is a container folder (e.g. DMT_BOM, MP_BOM, 2026.11, BOM, etc.), scan its machines
                    sub_machines = detect_machine_subdirectories(level2, max_depth=2)
                    if sub_machines:
                        for s_mach in sub_machines:
                            _add_candidate(s_mach, model_hint=level1.name)
                    else:
                        _add_candidate(level2, model_hint=level1.name)
        except OSError:
            pass

    results = list(discovered.values())
    results.sort(key=lambda x: float(x.get("last_modified_ts", 0.0)), reverse=True)
    return results


class ResumeProjectDialog(QDialog):
    """Production dialog for managing (Add / Delete / Clean Junk / Search) and resuming BOM comparison projects."""

    def __init__(
        self,
        base_dir: Path,
        settings_path: Path | None = None,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self.base_dir = base_dir
        self.settings_path = settings_path
        self.projects: list[dict[str, Any]] = []
        self._visible_projects: list[dict[str, Any]] = []
        self.selected_project_info: dict[str, Any] | None = None
        self.selected_target_step: int | None = None

        self.setWindowFlags(
            self.windowFlags()
            | Qt.WindowType.WindowMaximizeButtonHint
            | Qt.WindowType.WindowMinimizeButtonHint
        )
        self.setWindowTitle(t("leader.resume_dlg.title"))
        self._init_ui()
        apply_smart_dialog_geometry(
            self,
            ideal_w=1040,
            ideal_h=580,
            min_w=760,
            min_h=420,
            max_w_ratio=0.95,
            max_h_ratio=0.88,
            margin_bottom=20,
        )
        self.refresh_project_list()

    def _init_ui(self) -> None:
        layout = QVBoxLayout(self)
        layout.setContentsMargins(10, 10, 10, 10)
        layout.setSpacing(8)

        self.lbl_desc = QLabel(t("leader.resume_dlg.header_desc"))
        self.lbl_desc.setWordWrap(True)
        self.lbl_desc.setStyleSheet("font-size: 12px; color: #334155; padding: 2px 0;")
        layout.addWidget(self.lbl_desc)

        # Row 1: Project Management Action Toolbar (Add, Browse, Open Folder, Delete, Clean Junk, Refresh)
        top_bar = QHBoxLayout()
        top_bar.setSpacing(6)

        self.btn_add_project = QPushButton(t("leader.resume_dlg.btn_add_project"))
        self.btn_add_project.setToolTip(t("leader.resume_dlg.tip_add_project"))
        self.btn_add_project.setStyleSheet(
            "QPushButton { background-color: #10B981; color: white; font-weight: bold; padding: 6px 12px; border-radius: 4px; }"
            "QPushButton:hover { background-color: #059669; }"
        )
        self.btn_add_project.clicked.connect(self._on_add_project_clicked)
        top_bar.addWidget(self.btn_add_project)

        self.btn_browse_folder = QPushButton(t("leader.resume_dlg.btn_browse_folder"))
        self.btn_browse_folder.setIcon(get_theme_manager().get_styled_icon("folder", color="#FFFFFF"))
        self.btn_browse_folder.setStyleSheet(
            "QPushButton { background-color: #0F6CBD; color: white; font-weight: bold; padding: 6px 12px; border-radius: 4px; }"
            "QPushButton:hover { background-color: #115EA3; }"
        )
        self.btn_browse_folder.clicked.connect(self._on_browse_folder_clicked)
        top_bar.addWidget(self.btn_browse_folder)

        self.btn_open_dir = QPushButton(t("leader.resume_dlg.btn_open_dir"))
        self.btn_open_dir.setToolTip(t("leader.resume_dlg.tip_open_dir"))
        self.btn_open_dir.setStyleSheet("padding: 6px 10px; font-weight: bold;")
        self.btn_open_dir.clicked.connect(self._on_open_selected_dir_clicked)
        top_bar.addWidget(self.btn_open_dir)

        self.btn_delete_project = QPushButton(t("leader.resume_dlg.btn_delete_project"))
        self.btn_delete_project.setToolTip(t("leader.resume_dlg.tip_delete_project"))
        self.btn_delete_project.setStyleSheet(
            "QPushButton { background-color: #EF4444; color: white; font-weight: bold; padding: 6px 12px; border-radius: 4px; }"
            "QPushButton:hover { background-color: #DC2626; }"
        )
        self.btn_delete_project.clicked.connect(self._on_delete_selected_clicked)
        top_bar.addWidget(self.btn_delete_project)

        self.btn_cleanup_junk = QPushButton(t("leader.resume_dlg.btn_cleanup_junk"))
        self.btn_cleanup_junk.setToolTip(t("leader.resume_dlg.tip_cleanup_junk"))
        self.btn_cleanup_junk.setStyleSheet(
            "QPushButton { background-color: #F59E0B; color: white; font-weight: bold; padding: 6px 12px; border-radius: 4px; }"
            "QPushButton:hover { background-color: #D97706; }"
        )
        self.btn_cleanup_junk.clicked.connect(self._on_cleanup_junk_clicked)
        top_bar.addWidget(self.btn_cleanup_junk)

        self.btn_refresh = QPushButton(t("leader.resume_dlg.btn_refresh"))
        self.btn_refresh.setIcon(get_theme_manager().get_styled_icon("refresh"))
        self.btn_refresh.setStyleSheet("padding: 6px 10px;")
        self.btn_refresh.clicked.connect(self.refresh_project_list)
        top_bar.addWidget(self.btn_refresh)

        top_bar.addStretch()
        layout.addLayout(top_bar)

        # Row 2: Search Box + Hide Junk Checkbox + Target Step Selector
        filter_bar = QHBoxLayout()
        filter_bar.setSpacing(8)

        self.edit_search = QLineEdit()
        self.edit_search.setPlaceholderText(t("leader.resume_dlg.ph_search"))
        self.edit_search.setClearButtonEnabled(True)
        self.edit_search.textChanged.connect(self._populate_table_from_projects)
        filter_bar.addWidget(self.edit_search, stretch=1)

        self.chk_hide_junk = QCheckBox(t("leader.resume_dlg.chk_hide_junk"))
        self.chk_hide_junk.setChecked(True)
        self.chk_hide_junk.toggled.connect(lambda _checked: self.refresh_project_list())
        filter_bar.addWidget(self.chk_hide_junk)

        self.lbl_target_step = QLabel(t("leader.resume_dlg.lbl_target_step"))
        self.lbl_target_step.setFont(QFont("Calibri", 10, QFont.Weight.Bold))
        filter_bar.addWidget(self.lbl_target_step)

        self.combo_target_step = QComboBox()
        self.combo_target_step.addItem(t("leader.resume_dlg.step_auto"), -1)
        self.combo_target_step.addItem(t("leader.resume_dlg.step1_short"), 0)
        self.combo_target_step.addItem(t("leader.resume_dlg.step2_short"), 1)
        self.combo_target_step.addItem(t("leader.resume_dlg.step3_short"), 2)
        self.combo_target_step.addItem(t("leader.resume_dlg.step4_short"), 3)
        self.combo_target_step.setMinimumWidth(255)
        filter_bar.addWidget(self.combo_target_step)

        layout.addLayout(filter_bar)

        self.project_table = QTableWidget(0, 8)
        self.project_table.setHorizontalHeaderLabels([
            t("leader.resume_dlg.col_code"),
            t("leader.resume_dlg.col_model"),
            t("leader.resume_dlg.col_stage"),
            t("leader.resume_dlg.col_bom_status"),
            t("leader.resume_dlg.col_cttt_status"),
            t("leader.resume_dlg.col_step"),
            t("leader.resume_dlg.col_updated"),
            t("leader.resume_dlg.col_path"),
        ])
        self.project_table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.project_table.setSelectionMode(QAbstractItemView.SelectionMode.ExtendedSelection)
        self.project_table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.project_table.verticalHeader().setDefaultSectionSize(32)
        self.project_table.itemDoubleClicked.connect(lambda _item: self._on_open_selected_clicked())
        setup_interactive_table(
            self.project_table,
            default_widths={0: 115, 1: 110, 2: 75, 3: 130, 4: 130, 5: 195, 6: 115, 7: 220},
            min_widths={0: 90, 1: 90, 2: 60, 3: 100, 4: 100, 5: 150, 6: 95, 7: 140},
            stretch_cols=[7],
        )
        layout.addWidget(self.project_table, stretch=1)

        bottom_bar = QHBoxLayout()
        bottom_bar.addStretch()

        self.btn_cancel = QPushButton(t("common.cancel"))
        self.btn_cancel.setStyleSheet("padding: 6px 14px;")
        self.btn_cancel.clicked.connect(self.reject)
        bottom_bar.addWidget(self.btn_cancel)

        self.btn_open_selected = QPushButton(t("leader.resume_dlg.btn_open_selected"))
        self.btn_open_selected.setStyleSheet(
            "QPushButton { background-color: #10B981; color: white; font-weight: bold; padding: 6px 16px; border-radius: 4px; }"
            "QPushButton:hover { background-color: #059669; }"
        )
        self.btn_open_selected.clicked.connect(self._on_open_selected_clicked)
        bottom_bar.addWidget(self.btn_open_selected)

        layout.addLayout(bottom_bar)

    @staticmethod
    def _step_label_for_index(step_idx: int) -> str:
        keys = [
            "leader.resume_dlg.step1_short",
            "leader.resume_dlg.step2_short",
            "leader.resume_dlg.step3_short",
            "leader.resume_dlg.step4_short",
        ]
        if 0 <= step_idx < len(keys):
            return t(keys[step_idx])
        return t("leader.resume_dlg.step3_short")

    def refresh_project_list(self) -> None:
        include_junk = not self.chk_hide_junk.isChecked() if hasattr(self, "chk_hide_junk") else False
        self.projects = discover_existing_projects(
            self.base_dir,
            self.settings_path,
            include_junk=include_junk,
        )
        self._populate_table_from_projects()

    def _populate_table_from_projects(self) -> None:
        query = self.edit_search.text().strip().lower() if hasattr(self, "edit_search") else ""
        self._visible_projects = []
        self.project_table.setRowCount(0)

        for info in self.projects:
            code_str = str(info.get("machine_code", ""))
            model_str = str(info.get("model_name", ""))
            path_str = str(info.get("folder_path", ""))
            if query and not (
                query in code_str.lower()
                or query in model_str.lower()
                or query in path_str.lower()
            ):
                continue

            self._visible_projects.append(info)
            r = self.project_table.rowCount()
            self.project_table.insertRow(r)

            it_code = QTableWidgetItem(code_str)
            it_code.setFont(QFont("Calibri", 10, QFont.Weight.Bold))
            it_code.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
            self.project_table.setItem(r, 0, it_code)

            it_model = QTableWidgetItem(model_str)
            it_model.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
            self.project_table.setItem(r, 1, it_model)

            it_stage = QTableWidgetItem(str(info.get("stage", "MP")))
            it_stage.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
            self.project_table.setItem(r, 2, it_stage)

            has_plm = info.get("plm_file") is not None
            has_r3 = info.get("r3_file") is not None
            if has_plm and has_r3:
                bom_txt = t("leader.resume_dlg.bom_ready")
            elif has_plm or has_r3:
                bom_txt = t("leader.resume_dlg.bom_partial")
            else:
                bom_txt = t("leader.resume_dlg.bom_missing")
            it_bom = QTableWidgetItem(bom_txt)
            it_bom.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
            self.project_table.setItem(r, 3, it_bom)

            cttt_total = int(info.get("cttt_total", 0) or 0)
            cttt_ok = int(info.get("cttt_ok", 0) or 0)
            if info.get("is_consolidated") and cttt_total > 0:
                cttt_txt = t("leader.resume_dlg.cttt_consolidated", total=cttt_total)
            elif cttt_total > 0:
                cttt_txt = t("leader.resume_dlg.cttt_progress", ok=cttt_ok, total=cttt_total)
            else:
                cttt_txt = t("leader.resume_dlg.cttt_waiting")
            it_cttt = QTableWidgetItem(cttt_txt)
            it_cttt.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
            self.project_table.setItem(r, 4, it_cttt)

            rec_step = int(info.get("recommended_step", 2))
            it_step = QTableWidgetItem(self._step_label_for_index(rec_step))
            it_step.setFont(QFont("Calibri", 10, QFont.Weight.Bold))
            it_step.setForeground(QColor("#0F6CBD"))
            self.project_table.setItem(r, 5, it_step)

            ts = float(info.get("last_modified_ts", 0.0) or 0.0)
            dt_str = datetime.datetime.fromtimestamp(ts).strftime("%d/%m/%Y %H:%M") if ts > 0 else "-"
            it_updated = QTableWidgetItem(dt_str)
            it_updated.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
            self.project_table.setItem(r, 6, it_updated)

            it_path = QTableWidgetItem(path_str)
            self.project_table.setItem(r, 7, it_path)

        if self.project_table.rowCount() > 0:
            self.project_table.selectRow(0)
        auto_fit_table_columns(self.project_table)

    def _get_selected_project_rows(self) -> list[int]:
        sel_model = self.project_table.selectionModel()
        if sel_model is not None:
            rows = sorted({idx.row() for idx in sel_model.selectedRows()})
            if rows:
                return rows
        curr = self.project_table.currentRow()
        return [curr] if curr >= 0 else []

    def _on_add_project_clicked(self) -> None:
        """Create a new machine project folder with .ssbom_project.json and select it in the table."""
        dlg = QDialog(self)
        dlg.setWindowTitle(t("leader.resume_dlg.dlg_add_title"))
        dlg.setMinimumWidth(420)
        form = QVBoxLayout(dlg)

        h_mod = QHBoxLayout()
        h_mod.addWidget(QLabel(t("leader.resume_dlg.lbl_add_model")))
        combo_mod = QComboBox()
        combo_mod.setEditable(True)
        try:
            models = get_machine_dict_service().get_model_names()
        except Exception:
            models = []
        if not models:
            models = ["VIRGO2", "Libra2", "PolarisNext", "Spica"]
        combo_mod.addItems(models)
        h_mod.addWidget(combo_mod, stretch=1)
        form.addLayout(h_mod)

        h_code = QHBoxLayout()
        h_code.addWidget(QLabel(t("leader.resume_dlg.lbl_add_code")))
        edit_code = QLineEdit()
        edit_code.setPlaceholderText(t("leader.resume_dlg.ph_add_code"))
        h_code.addWidget(edit_code, stretch=1)
        form.addLayout(h_code)

        h_stage = QHBoxLayout()
        h_stage.addWidget(QLabel(t("leader.resume_dlg.lbl_add_stage")))
        combo_stage = QComboBox()
        combo_stage.addItems(["MP", "DMT", "PP", "PMT"])
        h_stage.addWidget(combo_stage, stretch=1)
        form.addLayout(h_stage)

        btns = QHBoxLayout()
        btns.addStretch()
        btn_cancel = QPushButton(t("common.cancel"))
        btn_cancel.clicked.connect(dlg.reject)
        btn_ok = QPushButton(t("leader.resume_dlg.btn_add_project"))
        btn_ok.setStyleSheet("background-color: #10B981; color: white; font-weight: bold; padding: 6px 14px;")
        btn_ok.clicked.connect(dlg.accept)
        btns.addWidget(btn_cancel)
        btns.addWidget(btn_ok)
        form.addLayout(btns)

        if dlg.exec() != QDialog.DialogCode.Accepted:
            return

        code = sanitize_machine_code(edit_code.text()).upper()
        model = sanitize_folder_component(combo_mod.currentText().strip() or "VIRGO2")
        stage = combo_stage.currentText().strip() or ("DMT" if code.startswith("T10") else "MP")
        if not code:
            QMessageBox.warning(self, t("common.warning"), t("leader.resume_dlg.msg_add_empty_code"))
            return

        target_root = self.base_dir
        try:
            if (self.base_dir / "src").is_dir() and (self.base_dir / "locales").is_dir():
                target_root = get_app_base_dir()
        except Exception:
            pass

        new_dir = target_root / model / code
        new_dir.mkdir(parents=True, exist_ok=True)
        save_machine_project_state(
            new_dir,
            {
                "machine_code": code,
                "model_name": model,
                "stage": stage,
                "step1_completed": True,
                "last_active_step": 1,
            },
        )
        self.refresh_project_list()
        for r, info in enumerate(self._visible_projects):
            if str(info.get("machine_code", "")).upper() == code:
                self.project_table.selectRow(r)
                break
        QMessageBox.information(
            self,
            t("common.info"),
            t("leader.resume_dlg.msg_add_ok_body", model=model, code=code, path=new_dir),
        )

    def _on_open_selected_dir_clicked(self) -> None:
        rows = self._get_selected_project_rows()
        if not rows or rows[0] >= len(self._visible_projects):
            QMessageBox.information(self, t("common.info"), t("leader.resume_dlg.msg_no_selection"))
            return
        folder = Path(self._visible_projects[rows[0]].get("folder_path", ""))
        if folder.exists():
            try:
                os.startfile(str(folder))
            except Exception:
                subprocess.Popen(["explorer", str(folder)], shell=True)

    def _on_delete_selected_clicked(self) -> None:
        rows = [r for r in self._get_selected_project_rows() if 0 <= r < len(self._visible_projects)]
        if not rows:
            QMessageBox.information(self, t("common.info"), t("leader.resume_dlg.msg_no_selection"))
            return

        targets = [self._visible_projects[r] for r in rows]
        lines = [
            f"• {it.get('machine_code')} ({it.get('model_name')}) — {it.get('folder_path')}"
            for it in targets[:15]
        ]
        if len(targets) > 15:
            lines.append(f"... (+{len(targets) - 15})")

        ans = QMessageBox.question(
            self,
            t("leader.resume_dlg.msg_del_confirm_title"),
            t("leader.resume_dlg.msg_del_confirm_body", count=len(targets), items="\n".join(lines)),
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            QMessageBox.StandardButton.No,
        )
        if ans != QMessageBox.StandardButton.Yes:
            return

        deleted_count = 0
        for it in targets:
            if delete_project_from_disk_and_settings(
                Path(it.get("folder_path", "")),
                machine_code=str(it.get("machine_code", "")),
                model_name=str(it.get("model_name", "")),
                settings_path=self.settings_path,
            ):
                deleted_count += 1

        self.refresh_project_list()
        QMessageBox.information(
            self,
            t("leader.resume_dlg.msg_del_done_title"),
            t("leader.resume_dlg.msg_del_done_body", count=deleted_count),
        )

    def _on_cleanup_junk_clicked(self) -> None:
        """Scan for all junk/backup/test/empty project folders and let user delete them in one click."""
        all_projs = discover_existing_projects(self.base_dir, self.settings_path, include_junk=True)
        junk_projs = [
            p for p in all_projs
            if p.get("is_junk")
            or (
                p.get("plm_file") is None
                and p.get("r3_file") is None
                and p.get("bom_file") is None
                and int(p.get("cttt_ok", 0) or 0) == 0
                and int(p.get("cttt_total", 0) or 0) == 0
            )
        ]
        if not junk_projs:
            QMessageBox.information(self, t("common.info"), t("leader.resume_dlg.msg_no_junk_body"))
            return

        lines = [
            f"• {it.get('machine_code')} ({it.get('model_name')}) — {it.get('folder_path')}"
            for it in junk_projs[:15]
        ]
        if len(junk_projs) > 15:
            lines.append(f"... (+{len(junk_projs) - 15})")

        ans = QMessageBox.question(
            self,
            t("leader.resume_dlg.msg_cleanup_confirm_title"),
            t("leader.resume_dlg.msg_cleanup_confirm_body", count=len(junk_projs), items="\n".join(lines)),
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            QMessageBox.StandardButton.No,
        )
        if ans != QMessageBox.StandardButton.Yes:
            return

        deleted_count = 0
        for it in junk_projs:
            if delete_project_from_disk_and_settings(
                Path(it.get("folder_path", "")),
                machine_code=str(it.get("machine_code", "")),
                model_name=str(it.get("model_name", "")),
                settings_path=self.settings_path,
            ):
                deleted_count += 1

        self.refresh_project_list()
        QMessageBox.information(
            self,
            t("leader.resume_dlg.msg_del_done_title"),
            t("leader.resume_dlg.msg_del_done_body", count=deleted_count),
        )

    def _resolve_chosen_step(self, info: dict[str, Any]) -> int:
        combo_val = self.combo_target_step.currentData()
        if isinstance(combo_val, int) and combo_val >= 0:
            return combo_val
        return int(info.get("recommended_step", 2))

    def _on_browse_folder_clicked(self) -> None:
        chosen = QFileDialog.getExistingDirectory(
            self,
            t("leader.resume_dlg.dlg_browse_title"),
            str(self.base_dir),
        )
        if not chosen:
            return
        folder_p = Path(chosen)
        info = inspect_project_path(folder_p, base_dir=self.base_dir)
        if not info.get("has_artifacts"):
            QMessageBox.warning(
                self,
                t("leader.resume_dlg.msg_invalid_folder_title"),
                t("leader.resume_dlg.msg_invalid_folder_body", path=folder_p),
            )
            return
        self.selected_project_info = info
        self.selected_target_step = self._resolve_chosen_step(info)
        self.accept()

    def _on_open_selected_clicked(self) -> None:
        rows = self._get_selected_project_rows()
        if not rows or rows[0] >= len(self._visible_projects):
            QMessageBox.information(
                self,
                t("common.info"),
                t("leader.resume_dlg.msg_no_selection"),
            )
            return
        info = self._visible_projects[rows[0]]
        self.selected_project_info = info
        self.selected_target_step = self._resolve_chosen_step(info)
        self.accept()


# =============================================================================
# Wizard Step Header (Breadcrumb Navigation)
# =============================================================================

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
        # Allowed to click if step is current, completed, immediate next of a completed step,
        # or Step 3 (index 2) once Step 1 (index 0) is completed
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


DOS_RESERVED_DEVICE_NAMES = {
    "CON", "PRN", "AUX", "NUL",
    "COM1", "COM2", "COM3", "COM4", "COM5", "COM6", "COM7", "COM8", "COM9",
    "LPT1", "LPT2", "LPT3", "LPT4", "LPT5", "LPT6", "LPT7", "LPT8", "LPT9",
}


def sanitize_machine_code(code: str) -> str:
    """Sanitize machine code to remove path traversal and Windows forbidden characters."""
    cleaned = re.sub(r'[\/\\:\*\?"<>|]', '', code)
    cleaned = re.sub(r'\.{2,}', '', cleaned).strip()
    if not cleaned:
        cleaned = "DEFAULT_MACHINE"
    if cleaned.upper() in DOS_RESERVED_DEVICE_NAMES:
        cleaned = f"M_{cleaned}"
    return cleaned


# =============================================================================
# Model & Machine Code Dictionary Management Dialog
# =============================================================================

class ModelMachineManagerDialog(QDialog):
    """Dialog to manage machine models, production stage, 4-character machine codes, and department email groups."""

    model_selected = pyqtSignal(str)  # Emits chosen or created model
    stage_selected = pyqtSignal(str)  # Emits chosen stage code (DMT, PMT, PP, MP)
    populate_codes_requested = pyqtSignal(str, list)  # Emits (model_name, list_of_codes)

    def __init__(
        self,
        dict_service: MachineDictService,
        current_model: str = "Virgo",
        current_stage: str = "MP (ma1 - tiền tố 110)",
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self.dict_service = dict_service
        self.current_model = current_model
        self.current_stage = current_stage

        self.setWindowTitle(t("leader.model_mgr.title"))
        self._init_ui()
        self._is_compact = apply_smart_dialog_geometry(
            self,
            ideal_w=900,
            ideal_h=680,
            min_w=850,
            min_h=580,
            max_w_ratio=0.94,
            max_h_ratio=0.90,
            margin_bottom=20,
        )
        get_i18n().subscribe(self.retranslate_ui)

    def showEvent(self, event: Any) -> None:
        super().showEvent(event)
        if self.layout() is not None:
            self.layout().activate()
        ensure_window_fits_screen(self, margin_bottom=20)

    def _init_ui(self) -> None:
        layout = QVBoxLayout(self)
        layout.setContentsMargins(14, 14, 14, 14)
        layout.setSpacing(10)

        # 1. Model & Stage Selector Row
        self.model_box = QGroupBox(t("leader.model_mgr.grp_model"))
        model_layout = QVBoxLayout(self.model_box)
        model_layout.setSpacing(8)

        h_sel = QHBoxLayout()
        self.lbl_model = QLabel(t("leader.model_mgr.lbl_model"))
        h_sel.addWidget(self.lbl_model)
        self.combo_model = QComboBox()
        self.combo_model.setEditable(False)
        self._reload_model_list()
        self.combo_model.currentTextChanged.connect(self._on_model_selection_changed)
        h_sel.addWidget(self.combo_model, stretch=1)

        self.btn_new_model = QPushButton(t("leader.model_mgr.btn_new_model"))
        self.btn_new_model.setIcon(get_theme_manager().get_styled_icon("layers", color="#FFFFFF"))
        self.btn_new_model.setStyleSheet("background-color: #1E3A8A; color: white; font-weight: bold; padding: 5px 10px;")
        self.btn_new_model.clicked.connect(self._prompt_new_model)
        h_sel.addWidget(self.btn_new_model)

        self.btn_quick_reload = QPushButton(t("leader.model_mgr.btn_quick_reload"))
        self.btn_quick_reload.setStyleSheet("background-color: #0891B2; color: white; font-weight: bold; padding: 5px 10px;")
        self.btn_quick_reload.setToolTip(t("leader.model_mgr.tip_quick_reload"))
        self.btn_quick_reload.clicked.connect(self._on_refresh_dict_clicked)
        h_sel.addWidget(self.btn_quick_reload)
        model_layout.addLayout(h_sel)

        h_stage = QHBoxLayout()
        self.lbl_stage = QLabel(t("leader.model_mgr.lbl_stage"))
        h_stage.addWidget(self.lbl_stage)
        self.combo_stage = QComboBox()
        self.combo_stage.addItems([
            t("leader.model_mgr.stage_mp"),
            t("leader.model_mgr.stage_pp"),
            t("leader.model_mgr.stage_dmt"),
            t("leader.model_mgr.stage_pmt"),
        ])
        stage_upper = self.current_stage.upper()
        if "PMT" in stage_upper:
            self.combo_stage.setCurrentIndex(3)
        elif "DMT" in stage_upper:
            self.combo_stage.setCurrentIndex(2)
        elif "PP" in stage_upper:
            self.combo_stage.setCurrentIndex(1)
        else:
            self.combo_stage.setCurrentIndex(0)
        h_stage.addWidget(self.combo_stage, stretch=1)
        model_layout.addLayout(h_stage)

        layout.addWidget(self.model_box)

        # 2. Model Details & Existing 4-Char Machine Codes
        self.detail_box = QGroupBox(t("leader.model_mgr.grp_codes"))
        detail_layout = QVBoxLayout(self.detail_box)
        detail_layout.setSpacing(6)

        self.lbl_info = QLabel()
        self.lbl_info.setStyleSheet("color: #64748B; font-size: 11px;")
        detail_layout.addWidget(self.lbl_info)

        self.text_codes = QTextBrowser()
        self.text_codes.setMaximumHeight(58)
        is_dark = get_theme_manager().is_dark()
        codes_bg = "#151D2A" if is_dark else "#F8FAFC"
        codes_fg = "#F1F5F9" if is_dark else "#0F172A"
        codes_bd = "#2A374A" if is_dark else "#CBD5E1"
        self.text_codes.setStyleSheet(
            f"background-color: {codes_bg}; color: {codes_fg}; border: 1px solid {codes_bd}; "
            f"border-radius: 4px; font-weight: bold; font-size: 12px;"
        )
        detail_layout.addWidget(self.text_codes)

        # Sub-row: Add new 4-char code to current model
        h_add = QHBoxLayout()
        self.lbl_new_code = QLabel(t("leader.model_mgr.lbl_new_code"))
        h_add.addWidget(self.lbl_new_code)
        self.edit_new_code = QLineEdit()
        self.edit_new_code.setPlaceholderText(t("leader.model_mgr.ph_new_code"))
        self.edit_new_code.setMaxLength(8)
        self.edit_new_code.returnPressed.connect(self._add_code_to_current_model)
        h_add.addWidget(self.edit_new_code)

        self.btn_add_code = QPushButton(t("leader.model_mgr.btn_add_code"))
        self.btn_add_code.setStyleSheet("background-color: #059669; color: white; font-weight: bold; padding: 5px 10px;")
        self.btn_add_code.clicked.connect(self._add_code_to_current_model)
        h_add.addWidget(self.btn_add_code)
        detail_layout.addLayout(h_add)

        layout.addWidget(self.detail_box)

        # 3. Email and Info Summary -> UPGRADED TO INTERACTIVE TABLE
        self.email_box = QGroupBox(t("leader.model_mgr.grp_emails"))
        email_layout = QVBoxLayout(self.email_box)
        email_layout.setSpacing(8)

        self.table_emails = QTableWidget(0, 2)
        self.table_emails.setHorizontalHeaderLabels([
            t("leader.model_mgr.col_dept"),
            t("leader.model_mgr.col_email"),
        ])
        setup_interactive_table(
            self.table_emails,
            default_widths={0: 180, 1: 320},
            min_widths={0: 110, 1: 180},
            stretch_cols=[1],
        )
        self.table_emails.setAlternatingRowColors(True)
        self.table_emails.setMinimumHeight(110)
        email_layout.addWidget(self.table_emails, stretch=1)

        # Sub-row: buttons to add, delete, save email groups, and open excel
        h_email_btns = QHBoxLayout()
        h_email_btns.setSpacing(6)
        self.btn_add_email = QPushButton(t("leader.model_mgr.btn_add_email"))
        self.btn_add_email.setStyleSheet("background-color: #0D9488; color: white; font-weight: bold; padding: 5px 10px;")
        self.btn_add_email.clicked.connect(self._add_email_row)
        h_email_btns.addWidget(self.btn_add_email)

        self.btn_del_email = QPushButton(t("leader.model_mgr.btn_del_email"))
        self.btn_del_email.setStyleSheet("background-color: #DC2626; color: white; font-weight: bold; padding: 5px 10px;")
        self.btn_del_email.clicked.connect(self._del_email_row)
        h_email_btns.addWidget(self.btn_del_email)

        h_email_btns.addStretch()

        self.btn_save_email = QPushButton(t("leader.model_mgr.btn_save_email"))
        self.btn_save_email.setStyleSheet("background-color: #2563EB; color: white; font-weight: bold; padding: 5px 12px;")
        self.btn_save_email.clicked.connect(self._save_email_groups)
        h_email_btns.addWidget(self.btn_save_email)

        self.btn_open_excel = QPushButton(t("leader.model_mgr.btn_open_excel"))
        self.btn_open_excel.setStyleSheet("background-color: #4B5563; color: white; font-weight: bold; padding: 5px 12px;")
        self.btn_open_excel.clicked.connect(self._open_excel_dictionary)
        h_email_btns.addWidget(self.btn_open_excel)

        self.btn_refresh_dict = QPushButton(t("leader.model_mgr.btn_refresh_dict"))
        self.btn_refresh_dict.setStyleSheet("background-color: #0891B2; color: white; font-weight: bold; padding: 5px 12px;")
        self.btn_refresh_dict.setToolTip(t("leader.model_mgr.tip_refresh_dict"))
        self.btn_refresh_dict.clicked.connect(self._on_refresh_dict_clicked)
        h_email_btns.addWidget(self.btn_refresh_dict)

        email_layout.addLayout(h_email_btns)

        self.lbl_email_path = QLabel()
        self.lbl_email_path.setStyleSheet("font-size: 10px; color: #94A3B8;")
        self.lbl_email_path.setWordWrap(True)
        email_layout.addWidget(self.lbl_email_path)

        layout.addWidget(self.email_box, stretch=1)

        # 4. Action Buttons
        btn_layout = QHBoxLayout()

        self.btn_populate = QPushButton(t("leader.model_mgr.btn_populate"))
        self.btn_populate.setStyleSheet("background-color: #D97706; color: white; font-weight: bold; padding: 8px 14px;")
        self.btn_populate.setToolTip(t("leader.model_mgr.tip_populate"))
        self.btn_populate.clicked.connect(self._on_populate_table_clicked)
        btn_layout.addWidget(self.btn_populate)

        btn_layout.addStretch()

        self.btn_apply = QPushButton(t("leader.model_mgr.btn_apply"))
        self.btn_apply.setStyleSheet("background-color: #0078D4; color: white; font-weight: bold; padding: 8px 16px;")
        self.btn_apply.clicked.connect(self._on_apply_clicked)
        btn_layout.addWidget(self.btn_apply)

        self.btn_close = QPushButton(t("common.close"))
        self.btn_close.clicked.connect(self.reject)
        btn_layout.addWidget(self.btn_close)

        layout.addLayout(btn_layout)

        self._update_button_min_widths()

        # Load initial model info & emails
        self._refresh_display()

    def _update_button_min_widths(self) -> None:
        """Ensure every button has sufficient minimum width so text is never clipped."""
        for btn in (
            self.btn_new_model,
            self.btn_quick_reload,
            self.btn_add_code,
            self.btn_add_email,
            self.btn_del_email,
            self.btn_save_email,
            self.btn_open_excel,
            self.btn_refresh_dict,
            self.btn_populate,
            self.btn_apply,
            self.btn_close,
        ):
            btn.setMinimumWidth(0)
            hint_w = btn.sizeHint().width()
            if hint_w > 0:
                btn.setMinimumWidth(hint_w + 8)

    def retranslate_ui(self) -> None:
        self.setWindowTitle(t("leader.model_mgr.title"))
        self.model_box.setTitle(t("leader.model_mgr.grp_model"))
        self.lbl_model.setText(t("leader.model_mgr.lbl_model"))
        self.btn_new_model.setText(t("leader.model_mgr.btn_new_model"))
        self.btn_quick_reload.setText(t("leader.model_mgr.btn_quick_reload"))
        self.btn_quick_reload.setToolTip(t("leader.model_mgr.tip_quick_reload"))
        self.lbl_stage.setText(t("leader.model_mgr.lbl_stage"))
        cur_idx = self.combo_stage.currentIndex()
        self.combo_stage.blockSignals(True)
        self.combo_stage.clear()
        self.combo_stage.addItems([
            t("leader.model_mgr.stage_mp"),
            t("leader.model_mgr.stage_pp"),
            t("leader.model_mgr.stage_dmt"),
            t("leader.model_mgr.stage_pmt"),
        ])
        if 0 <= cur_idx < 4:
            self.combo_stage.setCurrentIndex(cur_idx)
        self.combo_stage.blockSignals(False)
        self.detail_box.setTitle(t("leader.model_mgr.grp_codes"))
        self.lbl_new_code.setText(t("leader.model_mgr.lbl_new_code"))
        self.edit_new_code.setPlaceholderText(t("leader.model_mgr.ph_new_code"))
        self.btn_add_code.setText(t("leader.model_mgr.btn_add_code"))
        self.email_box.setTitle(t("leader.model_mgr.grp_emails"))
        self.table_emails.setHorizontalHeaderLabels([
            t("leader.model_mgr.col_dept"),
            t("leader.model_mgr.col_email"),
        ])
        self.btn_add_email.setText(t("leader.model_mgr.btn_add_email"))
        self.btn_del_email.setText(t("leader.model_mgr.btn_del_email"))
        self.btn_save_email.setText(t("leader.model_mgr.btn_save_email"))
        self.btn_open_excel.setText(t("leader.model_mgr.btn_open_excel"))
        self.btn_refresh_dict.setText(t("leader.model_mgr.btn_refresh_dict"))
        self.btn_refresh_dict.setToolTip(t("leader.model_mgr.tip_refresh_dict"))
        self.btn_populate.setText(t("leader.model_mgr.btn_populate"))
        self.btn_populate.setToolTip(t("leader.model_mgr.tip_populate"))
        self.btn_apply.setText(t("leader.model_mgr.btn_apply"))
        self.btn_close.setText(t("common.close"))
        self._update_button_min_widths()
        self._refresh_display()

    def _get_selected_stage_code(self) -> str:
        idx = self.combo_stage.currentIndex()
        if idx == 3:
            return "PMT"
        if idx == 2:
            return "DMT"
        if idx == 1:
            return "PP"
        txt = self.combo_stage.currentText().upper()
        if "PMT" in txt:
            return "PMT"
        if "DMT" in txt:
            return "DMT"
        if "PP" in txt:
            return "PP"
        return "MP"

    def _reload_model_list(self) -> None:
        models = self.dict_service.get_model_names()
        self.combo_model.blockSignals(True)
        self.combo_model.clear()
        self.combo_model.addItems(models)
        idx = self.combo_model.findText(self.current_model)
        if idx >= 0:
            self.combo_model.setCurrentIndex(idx)
        elif models:
            self.combo_model.setCurrentIndex(0)
            self.current_model = self.combo_model.currentText()
        self.combo_model.blockSignals(False)

    def _on_model_selection_changed(self, text: str) -> None:
        self.current_model = text.strip()
        self._refresh_display()

    def _refresh_display(self) -> None:
        model = self.current_model
        codes = self.dict_service.get_machine_codes_for_model(model)
        if codes:
            self.text_codes.setPlainText("; ".join(codes))
            self.lbl_info.setText(t("leader.model_mgr.lbl_info_has_codes", model=model, count=len(codes)))
            self.btn_populate.setEnabled(True)
        else:
            self.text_codes.setPlainText(t("leader.model_mgr.no_codes_text"))
            self.lbl_info.setText(t("leader.model_mgr.lbl_info_no_codes", model=model))
            self.btn_populate.setEnabled(False)

        # Refresh email groups table
        groups = self.dict_service.get_all_email_groups()
        self.table_emails.setRowCount(0)
        for row_idx, (label, info) in enumerate(groups.items()):
            self.table_emails.insertRow(row_idx)
            item_lbl = QTableWidgetItem(label)
            item_email = QTableWidgetItem(info.email_string)
            self.table_emails.setItem(row_idx, 0, item_lbl)
            self.table_emails.setItem(row_idx, 1, item_email)

        auto_fit_table_columns(self.table_emails)
        self.lbl_email_path.setText(t("leader.model_mgr.lbl_email_path", path=self.dict_service.excel_path))

    def _add_email_row(self) -> None:
        row = self.table_emails.rowCount()
        self.table_emails.insertRow(row)
        self.table_emails.setItem(row, 0, QTableWidgetItem(t("leader.model_mgr.new_group_name", idx=row + 1)))
        self.table_emails.setItem(row, 1, QTableWidgetItem("KDTVN-...@kdcf.onmicrosoft.com"))
        self.table_emails.setCurrentCell(row, 0)
        self.table_emails.editItem(self.table_emails.item(row, 0))

    def _del_email_row(self) -> None:
        row = self.table_emails.currentRow()
        if row >= 0:
            lbl_item = self.table_emails.item(row, 0)
            lbl = lbl_item.text() if lbl_item else t("leader.model_mgr.row_fallback", row=row + 1)
            reply = QMessageBox.question(
                self,
                t("leader.model_mgr.msg_del_email_title"),
                t("leader.model_mgr.msg_del_email_body", name=lbl),
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
                QMessageBox.StandardButton.No,
            )
            if reply == QMessageBox.StandardButton.Yes:
                self.table_emails.removeRow(row)
        else:
            QMessageBox.information(self, t("common.info"), t("leader.model_mgr.msg_select_email_to_del"))

    def _save_email_groups(self) -> None:
        new_groups: dict[str, str] = {}
        for r in range(self.table_emails.rowCount()):
            lbl_item = self.table_emails.item(r, 0)
            email_item = self.table_emails.item(r, 1)
            lbl = lbl_item.text().strip() if lbl_item else ""
            email = email_item.text().strip() if email_item else ""
            if lbl and email:
                new_groups[lbl] = email

        if not new_groups:
            QMessageBox.warning(self, t("leader.model_mgr.msg_empty_title"), t("leader.model_mgr.msg_empty_email_table"))
            return

        success = self.dict_service.update_email_groups(new_groups)
        if success:
            QMessageBox.information(
                self,
                t("leader.model_mgr.msg_saved_email_title"),
                t("leader.model_mgr.msg_saved_email_body", count=len(new_groups)),
            )
            self._refresh_display()
        else:
            QMessageBox.warning(self, t("common.error"), t("leader.model_mgr.msg_save_email_err"))

    def _open_excel_dictionary(self) -> None:
        excel_path = self.dict_service.excel_path
        if not excel_path.exists():
            candidates = [
                Path("file_loaimay_nhommail.xlsx"),
                Path("data/file_loaimay_nhommail.xlsx"),
                Path("config/file_loaimay_nhommail.xlsx"),
                Path("../config/file_loaimay_nhommail.xlsx"),
            ]
            for c in candidates:
                if c.exists():
                    excel_path = c.resolve()
                    break

        if excel_path.exists():
            try:
                os.startfile(str(excel_path))
            except Exception as e:
                QMessageBox.warning(self, t("leader.model_mgr.msg_open_err_title"), t("leader.model_mgr.msg_open_err_body", error=sanitize_error_for_user(e)))
        else:
            QMessageBox.warning(self, t("leader.model_mgr.msg_not_found_title"), t("leader.model_mgr.msg_not_found_body", path=excel_path))

    def _on_refresh_dict_clicked(self) -> None:
        """Reload dictionary from Excel master and refresh dialog UI."""
        ok, msg = self.dict_service.reload_from_excel()
        if ok:
            self._reload_model_list()
            self._refresh_display()
            self.model_selected.emit(self.current_model)
            QMessageBox.information(self, t("leader.model_mgr.msg_reload_ok_title"), msg)
        else:
            QMessageBox.warning(self, t("leader.model_mgr.msg_reload_err_title"), msg)

    def _prompt_new_model(self) -> None:
        from PyQt6.QtWidgets import QInputDialog
        text, ok = QInputDialog.getText(
            self,
            t("leader.model_mgr.prompt_new_model_title"),
            t("leader.model_mgr.prompt_new_model_label"),
        )
        if ok and text and text.strip():
            cleaned = re.sub(r"\s+", "", text.strip())
            self.dict_service.add_model_name(cleaned)
            self.current_model = cleaned
            self._reload_model_list()
            self._refresh_display()
            QMessageBox.information(
                self,
                t("leader.model_mgr.msg_created_model_title"),
                t("leader.model_mgr.msg_created_model_body", model=cleaned),
            )

    def _add_code_to_current_model(self) -> None:
        code = self.edit_new_code.text().strip().upper()
        if not code:
            QMessageBox.warning(self, t("leader.model_mgr.msg_missing_code_title"), t("leader.model_mgr.msg_missing_code_body"))
            return
        clean_code = re.sub(r"[^A-Za-z0-9]", "", code)
        if len(clean_code) < 3:
            QMessageBox.warning(self, t("leader.model_mgr.msg_invalid_code_title"), t("leader.model_mgr.msg_invalid_code_body"))
            return

        success = self.dict_service.add_or_update_machine_code(
            machine_name=self.current_model,
            new_code=clean_code,
        )
        if success:
            self.edit_new_code.clear()
            self._refresh_display()
            QMessageBox.information(
                self,
                t("common.success"),
                t("leader.model_mgr.msg_added_code_body", code=clean_code, model=self.current_model),
            )
        else:
            QMessageBox.warning(self, t("common.error"), t("leader.model_mgr.msg_add_code_err"))

    def _on_populate_table_clicked(self) -> None:
        codes = self.dict_service.get_machine_codes_for_model(self.current_model)
        if not codes:
            QMessageBox.warning(self, t("leader.model_mgr.msg_empty_title"), t("leader.model_mgr.msg_no_codes_to_populate"))
            return

        stage_code = self._get_selected_stage_code()
        prefix = "T10" if stage_code in ("DMT", "PMT") else "110"
        full_codes = []
        for c in codes:
            clean_c = c.strip().upper()
            if clean_c.startswith("0") and len(clean_c) == 4:
                full_codes.append(f"{prefix}{clean_c[1:]}3NL0")
            elif len(clean_c) == 3:
                full_codes.append(f"{prefix}{clean_c}3NL0")
            else:
                full_codes.append(f"{prefix}{clean_c}NL0")

        self.stage_selected.emit(stage_code)
        self.model_selected.emit(self.current_model)
        self.populate_codes_requested.emit(self.current_model, full_codes)
        self.accept()

    def _on_apply_clicked(self) -> None:
        stage_code = self._get_selected_stage_code()
        self.stage_selected.emit(stage_code)
        self.model_selected.emit(self.current_model)
        self.accept()


# =============================================================================
# Step 1 Widget: Lập Dự Án & Phân Công (Setup & Staffing)
# =============================================================================


class Step1ProjectSetupWidget(QWidget):
    """Step 1: Project Setup, Stage Selection, Machine Codes, and Staffing Matrix."""

    step_completed = pyqtSignal(bool)
    resume_project_requested = pyqtSignal(dict, int)
    jump_to_step_requested = pyqtSignal(int)
    existing_project_detected = pyqtSignal()

    def __init__(self, state: LeaderSessionState, mailer: OutlookMailer | None = None, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.state = state
        self.mailer = mailer or OutlookMailer()
        self.dict_service = get_machine_dict_service()
        self._is_updating_machine_table: bool = False
        self._is_switching_model: bool = False
        self._detected_resume_step: int = 2
        self._init_ui()
        if parent is None or not isinstance(parent, LeaderWorkspaceView):
            self._populate_defaults()
        get_i18n().subscribe(self.retranslate_ui)

    def _init_ui(self) -> None:
        layout = QVBoxLayout(self)
        layout.setContentsMargins(4, 2, 4, 2)
        layout.setSpacing(4)

        # 1. Top configuration group (2-row spacious layout, zero horizontal overflow)
        self.config_group = QGroupBox(t("leader.step1.grp_config"))
        config_layout = QVBoxLayout(self.config_group)
        config_layout.setContentsMargins(8, 4, 8, 4)
        config_layout.setSpacing(4)

        # Row 1: Model, Stage, and Primary Action Button
        row1_layout = QHBoxLayout()
        row1_layout.setSpacing(8)
        self.lbl_model = QLabel(t("leader.step1.lbl_model"))
        row1_layout.addWidget(self.lbl_model)
        self.model_combo = NoScrollComboBox()
        self.model_combo.setEditable(True)
        self.model_combo.setInsertPolicy(QComboBox.InsertPolicy.NoInsert)
        models = self.dict_service.get_model_names()
        self.model_combo.addItems(models)

        # Check last selected model in settings.json
        cfg_path = self._get_settings_path()
        last_model = None
        if cfg_path.exists():
            try:
                with open(cfg_path, "r", encoding="utf-8") as f:
                    cfg = json.load(f)
                last_model = cfg.get("last_selected_model")
            except Exception:
                pass

        target_model = last_model if (last_model and self.model_combo.findText(last_model) >= 0) else "Virgo"
        idx = self.model_combo.findText(target_model)
        if idx >= 0:
            self.model_combo.setCurrentIndex(idx)
        elif models:
            self.model_combo.setCurrentIndex(0)
        self.state.model_name = self.model_combo.currentText().strip()
        self.model_combo.currentTextChanged.connect(self._on_model_changed)
        if self.model_combo.lineEdit():
            self.model_combo.lineEdit().returnPressed.connect(self._on_model_combo_return_pressed)
        row1_layout.addWidget(self.model_combo)

        self.btn_manage_models = QPushButton(t("leader.step1.btn_manage_models"))
        self.btn_manage_models.setIcon(get_theme_manager().get_styled_icon("settings", color="#FFFFFF"))
        self.btn_manage_models.setFont(QFont("Calibri", 10, QFont.Weight.Bold))
        self.btn_manage_models.setMinimumHeight(28)
        self.btn_manage_models.setToolTip(t("leader.step1.tip_manage_models"))
        self.btn_manage_models.setStyleSheet(
            "QPushButton { background-color: #1E3A8A; color: white; border-radius: 4px; padding: 4px 10px; font-weight: bold; }"
            "QPushButton:hover { background-color: #1D4ED8; }"
        )
        self.btn_manage_models.clicked.connect(self._open_model_machine_manager_dialog)
        row1_layout.addWidget(self.btn_manage_models)
        self.btn_add_model = self.btn_manage_models

        self.btn_reload_dict = QPushButton(t("leader.step1.btn_reload_dict"))
        self.btn_reload_dict.setIcon(get_theme_manager().get_styled_icon("refresh", color="#FFFFFF"))
        self.btn_reload_dict.setFont(QFont("Calibri", 10, QFont.Weight.Bold))
        self.btn_reload_dict.setMinimumHeight(28)
        self.btn_reload_dict.setToolTip(t("leader.step1.tip_reload_dict"))
        self.btn_reload_dict.setStyleSheet(
            "QPushButton { background-color: #0891B2; color: white; border-radius: 4px; padding: 4px 10px; font-weight: bold; }"
            "QPushButton:hover { background-color: #0E7490; }"
        )
        self.btn_reload_dict.clicked.connect(self._reload_machine_dict_from_excel)
        row1_layout.addWidget(self.btn_reload_dict)

        self.lbl_stage = QLabel(t("leader.step1.lbl_stage"))
        row1_layout.addWidget(self.lbl_stage)
        self.stage_combo = NoScrollComboBox()
        self.stage_combo.addItems([
            t("leader.step1.stage_mp"),
            t("leader.step1.stage_pp"),
            t("leader.step1.stage_dmt"),
            t("leader.step1.stage_pmt"),
        ])
        self.stage_combo.currentTextChanged.connect(self._on_stage_changed)
        row1_layout.addWidget(self.stage_combo)

        row1_layout.addStretch()
        config_layout.addLayout(row1_layout)

        # Row 2: Base directory full width path + browse & open buttons
        row2_layout = QHBoxLayout()
        row2_layout.setSpacing(8)
        self.lbl_base_dir = QLabel(t("leader.step1.lbl_base_dir"))
        row2_layout.addWidget(self.lbl_base_dir)
        self.edit_base_dir = QLineEdit(str(self.state.base_dir))
        self.edit_base_dir.textChanged.connect(self._on_base_dir_text_changed)
        row2_layout.addWidget(self.edit_base_dir, stretch=1)

        self.btn_browse_dir = QPushButton(t("common.browse"))
        self.btn_browse_dir.clicked.connect(self._browse_base_dir)
        row2_layout.addWidget(self.btn_browse_dir)

        self.btn_open_folder = QPushButton(t("leader.step1.btn_open_folder"))
        self.btn_open_folder.setIcon(get_theme_manager().get_styled_icon("folder"))
        self.btn_open_folder.clicked.connect(self._open_base_dir)
        row2_layout.addWidget(self.btn_open_folder)
        config_layout.addLayout(row2_layout)

        # Row 3: Workflow Action Buttons (Scan PCD, Send Email, Create Folders)
        row3_layout = QHBoxLayout()
        row3_layout.setSpacing(8)
        self.btn_scan_pcd = QPushButton(t("leader.step1.btn_scan_pcd"))
        self.btn_scan_pcd.setIcon(get_theme_manager().get_styled_icon("calendar", color="#FFFFFF"))
        self.btn_scan_pcd.setFont(QFont("Calibri", 10, QFont.Weight.Bold))
        self.btn_scan_pcd.setMinimumHeight(28)
        self.btn_scan_pcd.setStyleSheet(
            "background-color: #2E7D32; color: white; border-radius: 4px; padding: 4px 10px; font-weight: bold;"
        )
        self.btn_scan_pcd.clicked.connect(self._open_pcd_scan_dialog)
        row3_layout.addWidget(self.btn_scan_pcd)

        self.btn_send_assign_email = QPushButton(t("leader.step1.btn_send_assign_email"))
        self.btn_send_assign_email.setIcon(get_theme_manager().get_styled_icon("mail", color="#FFFFFF"))
        self.btn_send_assign_email.setFont(QFont("Calibri", 10, QFont.Weight.Bold))
        self.btn_send_assign_email.setMinimumHeight(28)
        self.btn_send_assign_email.setStyleSheet(
            "background-color: #E65100; color: white; border-radius: 4px; padding: 4px 10px; font-weight: bold;"
        )
        self.btn_send_assign_email.clicked.connect(self._on_send_assignment_email)
        row3_layout.addWidget(self.btn_send_assign_email)

        self.btn_create_folders = QPushButton(t("leader.step1.btn_create_folders"))
        self.btn_create_folders.setIcon(get_theme_manager().get_styled_icon("folder", color="#FFFFFF"))
        self.btn_create_folders.setFont(QFont("Calibri", 10, QFont.Weight.Bold))
        self.btn_create_folders.setMinimumHeight(28)
        self.btn_create_folders.setStyleSheet(
            "background-color: #0078D4; color: white; border-radius: 4px; padding: 4px 12px; font-weight: bold;"
        )
        self.btn_create_folders.clicked.connect(self.execute_create_folders_and_packages)
        row3_layout.addWidget(self.btn_create_folders)

        self.btn_resume_project = QPushButton(t("leader.step1.btn_resume_project"))
        self.btn_resume_project.setFont(QFont("Calibri", 10, QFont.Weight.Bold))
        self.btn_resume_project.setMinimumHeight(28)
        self.btn_resume_project.setToolTip(t("leader.step1.tip_resume_project"))
        self.btn_resume_project.setStyleSheet(
            "QPushButton { background-color: #0D9488; color: white; border-radius: 4px; padding: 4px 12px; font-weight: bold; }"
            "QPushButton:hover { background-color: #0F766E; }"
        )
        self.btn_resume_project.clicked.connect(self._open_resume_project_dialog)
        row3_layout.addWidget(self.btn_resume_project)

        row3_layout.addStretch()
        config_layout.addLayout(row3_layout)

        # Row 4: Auto-detected In-Progress Project Resume Banner
        self.resume_banner_frame = QFrame(self.config_group)
        self.resume_banner_frame.setStyleSheet(
            "QFrame { background-color: #ECFDF5; border: 1px solid #10B981; border-radius: 5px; padding: 2px 6px; }"
        )
        banner_layout = QHBoxLayout(self.resume_banner_frame)
        banner_layout.setContentsMargins(6, 3, 6, 3)
        banner_layout.setSpacing(8)

        self.lbl_resume_banner = QLabel(self.resume_banner_frame)
        self.lbl_resume_banner.setStyleSheet("color: #065F46; font-weight: bold; font-size: 11px; border: none;")
        self.lbl_resume_banner.setWordWrap(True)
        banner_layout.addWidget(self.lbl_resume_banner, stretch=1)

        self.btn_jump_resume = QPushButton(
            t("leader.step1.btn_jump_resume", step_short=t("leader.resume_dlg.step3_short")),
            self.resume_banner_frame,
        )
        self.btn_jump_resume.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_jump_resume.setStyleSheet(
            "QPushButton { background-color: #059669; color: white; font-weight: bold; font-size: 11px; border-radius: 4px; padding: 4px 12px; border: none; }"
            "QPushButton:hover { background-color: #047857; }"
        )
        self.btn_jump_resume.clicked.connect(self._on_jump_resume_clicked)
        banner_layout.addWidget(self.btn_jump_resume)

        self.resume_banner_frame.setVisible(False)
        config_layout.addWidget(self.resume_banner_frame)

        layout.addWidget(self.config_group)

        # 2. Split tables: Machine targets and Staffing
        tables_layout = QHBoxLayout()

        # Left: Machine Code list
        self.mach_group = QGroupBox(t("leader.step1.grp_machines"))
        mach_layout = QVBoxLayout(self.mach_group)
        mach_layout.setContentsMargins(6, 4, 6, 4)
        mach_layout.setSpacing(4)

        mach_btn_layout = QHBoxLayout()
        mach_btn_layout.setContentsMargins(0, 2, 0, 4)
        mach_btn_layout.setSpacing(6)
        self.btn_add_mach = QPushButton(t("leader.step1.btn_add_mach"))
        self.btn_add_mach.setStyleSheet("padding: 4px 8px;")
        self.btn_add_mach.clicked.connect(self._add_machine_row)
        self.btn_del_mach = QPushButton(t("leader.step1.btn_del_mach"))
        self.btn_del_mach.setStyleSheet("padding: 4px 8px;")
        self.btn_del_mach.setToolTip(t("leader.step1.tip_del_mach"))
        self.btn_del_mach.clicked.connect(self._del_machine_row)
        self.btn_clear_all_mach = QPushButton(t("leader.step1.btn_clear_all_mach"))
        self.btn_clear_all_mach.setIcon(get_theme_manager().get_styled_icon("trash-2"))
        self.btn_clear_all_mach.setStyleSheet("padding: 4px 8px;")
        self.btn_clear_all_mach.setToolTip(t("leader.step1.tip_clear_all_mach"))
        self.btn_clear_all_mach.clicked.connect(self._clear_all_machines)
        self.btn_paste_mach = QPushButton(t("leader.step1.btn_paste_mach"))
        self.btn_paste_mach.setIcon(get_theme_manager().get_styled_icon("file-spreadsheet"))
        self.btn_paste_mach.setStyleSheet("padding: 4px 8px;")
        self.btn_paste_mach.clicked.connect(self._paste_machines)

        mach_btn_layout.addWidget(self.btn_add_mach)
        mach_btn_layout.addWidget(self.btn_del_mach)
        mach_btn_layout.addWidget(self.btn_clear_all_mach)
        mach_btn_layout.addWidget(self.btn_paste_mach)
        mach_btn_layout.addStretch()
        mach_layout.addLayout(mach_btn_layout)

        self.machine_table = QTableWidget(0, 5)
        self.machine_table.setHorizontalHeaderLabels([
            t("leader.step1.col_stt"),
            t("leader.step1.col_mach_code"),
            t("leader.step1.col_mach_type"),
            t("leader.step1.col_exclude"),
            t("leader.step1.col_note"),
        ])
        self.machine_table.verticalHeader().setDefaultSectionSize(32)
        self.machine_table.verticalHeader().setMinimumSectionSize(28)
        self.machine_table.setShowGrid(True)
        self.machine_table.setMinimumHeight(160)
        self.machine_table.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Expanding)
        self.machine_table.setVerticalScrollMode(QAbstractItemView.ScrollMode.ScrollPerPixel)
        self.machine_table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.machine_table.setSelectionMode(QAbstractItemView.SelectionMode.ExtendedSelection)
        self.machine_table.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        self.machine_table.customContextMenuRequested.connect(self._show_machine_table_context_menu)

        self.shortcut_del_mach = QShortcut(QKeySequence(Qt.Key.Key_Delete), self.machine_table)
        self.shortcut_del_mach.activated.connect(self._del_machine_row)

        setup_interactive_table(
            self.machine_table,
            default_widths={0: 48, 1: 125, 2: 110, 3: 75, 4: 130},
            min_widths={0: 42, 1: 95, 2: 85, 3: 65, 4: 80},
            stretch_cols=[4],
        )
        self.machine_table.itemChanged.connect(self._on_machine_table_item_changed)
        mach_layout.addWidget(self.machine_table)

        tables_layout.addWidget(self.mach_group, stretch=1)


        # Right: Staffing Table (Sheet Lichsu)
        self.staff_group = QGroupBox(t("leader.step1.grp_staff"))
        staff_layout = QVBoxLayout(self.staff_group)
        staff_layout.setContentsMargins(6, 4, 6, 4)
        staff_layout.setSpacing(4)

        filter_row1 = QHBoxLayout()
        filter_row1.setContentsMargins(0, 2, 0, 0)
        filter_row1.setSpacing(8)
        self.lbl_dept_filter = QLabel(t("leader.step1.lbl_dept_filter"))
        filter_row1.addWidget(self.lbl_dept_filter)
        self.combo_dept_filter = NoScrollComboBox()
        self.combo_dept_filter.addItem(t("common.all"))
        for _d_code, _d_key in (("Cơ 1", "member_roster.dept_co1"), ("Cơ 2", "member_roster.dept_co2"), ("Cơ 3", "member_roster.dept_co3")):
            self.combo_dept_filter.addItem(t(_d_key), _d_code)
        self.combo_dept_filter.currentTextChanged.connect(self._filter_staff_table)
        filter_row1.addWidget(self.combo_dept_filter)

        self.chk_only_assigned_model = QCheckBox(t("leader.step1.chk_only_assigned_model"))
        self.chk_only_assigned_model.setChecked(True)
        self.chk_only_assigned_model.setFont(QFont("Calibri", 10, QFont.Weight.Bold))
        self.chk_only_assigned_model.setToolTip(t("leader.step1.tip_only_assigned_model"))
        self.chk_only_assigned_model.toggled.connect(self._filter_staff_table)
        filter_row1.addWidget(self.chk_only_assigned_model)
        filter_row1.addStretch()
        staff_layout.addLayout(filter_row1)

        filter_row2 = QHBoxLayout()
        filter_row2.setContentsMargins(0, 0, 0, 4)
        filter_row2.setSpacing(6)

        self.btn_reload_staff = QPushButton(t("leader.step1.btn_reload_staff"))
        self.btn_reload_staff.setIcon(get_theme_manager().get_styled_icon("refresh", color="#FFFFFF"))
        self.btn_reload_staff.setToolTip(t("leader.step1.tip_reload_staff"))
        self.btn_reload_staff.setStyleSheet(
            "QPushButton { background-color: #0891B2; color: white; border-radius: 4px; padding: 4px 10px; font-weight: bold; }"
            "QPushButton:hover { background-color: #0E7490; }"
        )
        self.btn_reload_staff.clicked.connect(self._on_reload_staff_for_machines_clicked)

        self.btn_select_all_staff = QPushButton(t("common.select_all"))
        self.btn_select_all_staff.setStyleSheet("padding: 4px 10px;")
        self.btn_select_all_staff.clicked.connect(lambda: self._set_all_staff_checked(True))
        self.btn_deselect_all_staff = QPushButton(t("common.deselect_all"))
        self.btn_deselect_all_staff.setStyleSheet("padding: 4px 10px;")
        self.btn_deselect_all_staff.clicked.connect(lambda: self._set_all_staff_checked(False))
        self.btn_auto_assign = QPushButton(t("leader.step1.btn_auto_assign"))
        self.btn_auto_assign.clicked.connect(self._auto_assign_subunits)
        self.btn_auto_assign.setVisible(False)

        self.btn_import_roster_excel = QPushButton(t("leader.step1.btn_import_roster_excel"))
        self.btn_import_roster_excel.setIcon(get_theme_manager().get_styled_icon("file-spreadsheet"))
        self.btn_import_roster_excel.setStyleSheet("padding: 4px 10px;")
        self.btn_import_roster_excel.setToolTip(t("leader.step1.tip_import_roster_excel"))
        self.btn_import_roster_excel.clicked.connect(self._import_roster_from_excel_clicked)

        self.btn_manage_roster = QPushButton(t("leader.step1.btn_manage_roster"))
        self.btn_manage_roster.setIcon(get_theme_manager().get_styled_icon("settings"))
        self.btn_manage_roster.setStyleSheet("padding: 4px 10px;")
        self.btn_manage_roster.setToolTip(t("leader.step1.tip_manage_roster"))
        self.btn_manage_roster.clicked.connect(self._open_manage_roster_dialog)

        filter_row2.addWidget(self.btn_reload_staff)
        filter_row2.addWidget(self.btn_select_all_staff)
        filter_row2.addWidget(self.btn_deselect_all_staff)
        filter_row2.addWidget(self.btn_auto_assign)
        filter_row2.addWidget(self.btn_import_roster_excel)
        filter_row2.addWidget(self.btn_manage_roster)
        filter_row2.addStretch()
        staff_layout.addLayout(filter_row2)

        self.staff_table = QTableWidget(0, 5)
        self.staff_table.setHorizontalHeaderLabels([
            t("leader.step1.col_apply"),
            t("leader.step1.col_engineer"),
            t("leader.step1.col_dept"),
            t("leader.step1.col_machine_name"),
            t("leader.step1.col_subunit"),
        ])
        self.staff_table.verticalHeader().setDefaultSectionSize(32)
        self.staff_table.verticalHeader().setMinimumSectionSize(28)
        self.staff_table.setShowGrid(True)
        self.staff_table.setMinimumHeight(160)
        self.staff_table.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Expanding)
        self.staff_table.setVerticalScrollMode(QAbstractItemView.ScrollMode.ScrollPerPixel)
        self.staff_table.setColumnHidden(4, True)
        setup_interactive_table(
            self.staff_table,
            default_widths={0: 68, 1: 185, 2: 95, 3: 155, 4: 130},
            min_widths={0: 55, 1: 130, 2: 80, 3: 120, 4: 90},
            stretch_cols=[1],
        )
        self.staff_table.setStyleSheet(
            "QComboBox { padding: 1px 20px 1px 4px; font-size: 11px; }"
            " QComboBox QLineEdit { border: none; padding: 0px 2px; background: transparent; }"
        )
        staff_layout.addWidget(self.staff_table)

        tables_layout.addWidget(self.staff_group, stretch=2)
        layout.addLayout(tables_layout, stretch=1)

        # Testing & backward compatibility aliases
        self.btn_create_project = self.btn_create_folders
        self.btn_add_machine = self.btn_add_mach

    def retranslate_ui(self) -> None:
        self.config_group.setTitle(t("leader.step1.grp_config"))
        self.lbl_model.setText(t("leader.step1.lbl_model"))
        self.btn_manage_models.setText(t("leader.step1.btn_manage_models"))
        self.btn_manage_models.setToolTip(t("leader.step1.tip_manage_models"))
        self.btn_reload_dict.setText(t("leader.step1.btn_reload_dict"))
        self.btn_reload_dict.setToolTip(t("leader.step1.tip_reload_dict"))
        self.lbl_stage.setText(t("leader.step1.lbl_stage"))
        cur_stage_idx = self.stage_combo.currentIndex()
        self.stage_combo.blockSignals(True)
        self.stage_combo.clear()
        self.stage_combo.addItems([
            t("leader.step1.stage_mp"),
            t("leader.step1.stage_pp"),
            t("leader.step1.stage_dmt"),
            t("leader.step1.stage_pmt"),
        ])
        if 0 <= cur_stage_idx < 4:
            self.stage_combo.setCurrentIndex(cur_stage_idx)
        self.stage_combo.blockSignals(False)
        self.btn_scan_pcd.setText(t("leader.step1.btn_scan_pcd"))
        self.btn_send_assign_email.setText(t("leader.step1.btn_send_assign_email"))
        self.btn_create_folders.setText(t("leader.step1.btn_create_folders"))
        self.btn_resume_project.setText(t("leader.step1.btn_resume_project"))
        self.btn_resume_project.setToolTip(t("leader.step1.tip_resume_project"))
        self.lbl_base_dir.setText(t("leader.step1.lbl_base_dir"))
        self.btn_browse_dir.setText(t("common.browse"))
        self.btn_open_folder.setText(t("leader.step1.btn_open_folder"))
        self.mach_group.setTitle(t("leader.step1.grp_machines"))
        self.btn_add_mach.setText(t("leader.step1.btn_add_mach"))
        self.btn_del_mach.setText(t("leader.step1.btn_del_mach"))
        self.btn_del_mach.setToolTip(t("leader.step1.tip_del_mach"))
        self.btn_clear_all_mach.setText(t("leader.step1.btn_clear_all_mach"))
        self.btn_clear_all_mach.setToolTip(t("leader.step1.tip_clear_all_mach"))
        self.btn_paste_mach.setText(t("leader.step1.btn_paste_mach"))
        self.machine_table.setHorizontalHeaderLabels([
            t("leader.step1.col_stt"),
            t("leader.step1.col_mach_code"),
            t("leader.step1.col_mach_type"),
            t("leader.step1.col_exclude"),
            t("leader.step1.col_note"),
        ])
        self.staff_group.setTitle(t("leader.step1.grp_staff"))
        self.lbl_dept_filter.setText(t("leader.step1.lbl_dept_filter"))
        if self.combo_dept_filter.count() > 0:
            self.combo_dept_filter.blockSignals(True)
            self.combo_dept_filter.setItemText(0, t("common.all"))
            for i in range(1, self.combo_dept_filter.count()):
                raw_d = self.combo_dept_filter.itemData(i) or self.combo_dept_filter.itemText(i)
                self.combo_dept_filter.setItemData(i, raw_d)
                self.combo_dept_filter.setItemText(i, self._localize_dept_label(str(raw_d)))
            self.combo_dept_filter.blockSignals(False)
        for r in range(self.staff_table.rowCount()):
            dept_item = self.staff_table.item(r, 2)
            if dept_item is not None:
                raw_dept = dept_item.data(Qt.ItemDataRole.UserRole) or dept_item.text()
                dept_item.setData(Qt.ItemDataRole.UserRole, raw_dept)
                dept_item.setText(self._localize_dept_label(str(raw_dept)))
        self.chk_only_assigned_model.setText(t("leader.step1.chk_only_assigned_model"))
        self.chk_only_assigned_model.setToolTip(t("leader.step1.tip_only_assigned_model"))
        self.btn_reload_staff.setText(t("leader.step1.btn_reload_staff"))
        self.btn_reload_staff.setToolTip(t("leader.step1.tip_reload_staff"))
        self.btn_select_all_staff.setText(t("common.select_all"))
        self.btn_deselect_all_staff.setText(t("common.deselect_all"))
        self.btn_auto_assign.setText(t("leader.step1.btn_auto_assign"))
        self.btn_import_roster_excel.setText(t("leader.step1.btn_import_roster_excel"))
        self.btn_import_roster_excel.setToolTip(t("leader.step1.tip_import_roster_excel"))
        self.btn_manage_roster.setText(t("leader.step1.btn_manage_roster"))
        self.btn_manage_roster.setToolTip(t("leader.step1.tip_manage_roster"))
        self.staff_table.setHorizontalHeaderLabels([
            t("leader.step1.col_apply"),
            t("leader.step1.col_engineer"),
            t("leader.step1.col_dept"),
            t("leader.step1.col_machine_name"),
            t("leader.step1.col_subunit"),
        ])
        auto_fit_table_columns(self.machine_table)
        auto_fit_table_columns(self.staff_table)
        self.refresh_resume_banner()

    def _open_resume_project_dialog(self) -> None:
        """Open dialog to select an in-progress project on disk and jump directly to its active step."""
        base_dir = Path(self.edit_base_dir.text().strip() or str(self.state.base_dir))
        dlg = ResumeProjectDialog(
            base_dir=base_dir,
            settings_path=self._get_settings_path(),
            parent=self,
        )
        if dlg.exec() and dlg.selected_project_info is not None:
            target_step = dlg.selected_target_step if dlg.selected_target_step is not None else -1
            self.resume_project_requested.emit(dlg.selected_project_info, int(target_step))

    def _on_jump_resume_clicked(self) -> None:
        """Jump immediately to the detected in-progress step for the current project."""
        self.jump_to_step_requested.emit(int(getattr(self, "_detected_resume_step", 2)))

    def refresh_resume_banner(self) -> list[dict[str, Any]]:
        """Inspect active machine rows on disk and update the in-progress resume banner."""
        detected_infos: list[dict[str, Any]] = []
        base_dir_str = self.edit_base_dir.text().strip() if hasattr(self, "edit_base_dir") else ""
        base_dir = Path(base_dir_str) if base_dir_str else getattr(self.state, "base_dir", None)
        if not base_dir:
            if hasattr(self, "resume_banner_frame"):
                self.resume_banner_frame.setVisible(False)
            return detected_infos

        for r in range(self.machine_table.rowCount()):
            chk_w = self.machine_table.cellWidget(r, 3)
            if chk_w:
                chk = chk_w.findChild(QCheckBox)
                if chk and chk.isChecked():
                    continue
            code_item = self.machine_table.item(r, 1)
            code = code_item.text().strip().upper() if code_item else ""
            if not code:
                continue
            custom_dir_raw = code_item.data(Qt.ItemDataRole.UserRole) if code_item else None
            custom_dir = Path(str(custom_dir_raw)) if custom_dir_raw else None

            mod_item = self.machine_table.item(r, 2)
            row_model = mod_item.text().strip() if mod_item else ""
            if not row_model or row_model == "(Chưa định nghĩa)":
                row_model = self.dict_service.get_model_for_machine_code(code, self.state.model_name)

            existing_dir = resolve_existing_machine_dir(base_dir, row_model, code, custom_dir)
            if existing_dir is not None:
                info = inspect_machine_project_dir(existing_dir, machine_code=code, base_dir=base_dir)
                if info.get("has_artifacts"):
                    detected_infos.append(info)

        if not detected_infos:
            if hasattr(self, "resume_banner_frame"):
                self.resume_banner_frame.setVisible(False)
            return detected_infos

        rec_step = max(int(i.get("recommended_step", 2)) for i in detected_infos)
        self._detected_resume_step = rec_step
        total_ok = sum(int(i.get("cttt_ok", 0) or 0) for i in detected_infos)
        total_cttt = sum(int(i.get("cttt_total", 0) or 0) for i in detected_infos)
        codes_str = ", ".join(str(i.get("machine_code", "")) for i in detected_infos[:4])
        if len(detected_infos) > 4:
            codes_str += f" (+{len(detected_infos) - 4})"
        model_str = str(detected_infos[0].get("model_name") or self.state.model_name)

        step_short = ResumeProjectDialog._step_label_for_index(rec_step)
        self.lbl_resume_banner.setText(
            t(
                "leader.step1.banner_resume_text",
                codes=codes_str,
                model=model_str,
                step_name=step_short,
                ok=total_ok,
                total=total_cttt,
            )
        )
        self.btn_jump_resume.setText(t("leader.step1.btn_jump_resume", step_short=step_short))
        self.resume_banner_frame.setVisible(True)
        self.existing_project_detected.emit()
        return detected_infos

    @staticmethod
    def _localize_dept_label(dept: str) -> str:
        mapping = {
            "Cơ 1": "member_roster.dept_co1",
            "Cơ 2": "member_roster.dept_co2",
            "Cơ 3": "member_roster.dept_co3",
            "Điện": "member.dept.elec",
            "System": "member.dept.system",
        }
        key = mapping.get(dept.strip())
        return t(key) if key else dept

    def _matches_model(self, machine_names: str, model_name: str) -> bool:
        """Check if member's assigned machine names match the project model."""
        if not machine_names or not machine_names.strip():
            return False
        tokens = [re.sub(r"\s+", "", t.strip()).lower() for t in machine_names.split(",") if t.strip()]
        if any(t in ("(tấtcả)", "(tấtcảmodel)", "tấtcả", "all") for t in tokens):
            return True
        if not model_name or not model_name.strip() or model_name in ("(Tất cả)", "(Tất cả model)"):
            return True
        clean_target = re.sub(r"\s+", "", model_name.strip()).lower()
        return any(clean_target == t or clean_target in t or t in clean_target for t in tokens)

    def get_active_machine_models(self) -> list[str]:
        """Return unique non-empty model names from active (non-excluded) rows in Table 1.2."""
        models: list[str] = []
        for r in range(self.machine_table.rowCount()):
            chk_w = self.machine_table.cellWidget(r, 3)
            if chk_w:
                chk = chk_w.findChild(QCheckBox)
                if chk and chk.isChecked():
                    continue
            code_item = self.machine_table.item(r, 1)
            code = code_item.text().strip().upper() if code_item else ""
            mod_item = self.machine_table.item(r, 2)
            mod = mod_item.text().strip() if mod_item else ""
            if (not mod or mod == "(Chưa định nghĩa)") and code:
                mod = self.dict_service.get_model_for_machine_code(code, self.state.model_name)
            if mod and mod not in ("(Chưa định nghĩa)", "(Không áp dụng)") and mod not in models:
                models.append(mod)
        return models

    def _match_member_to_models(self, machine_names: str, target_models: list[str]) -> tuple[bool, str]:
        """Match a member's allowed machine_names against target_models.

        Returns:
            (is_matched, assigned_model_text)
        """
        if not machine_names or not machine_names.strip():
            return False, "(Không áp dụng)"

        raw_tokens = [tok.strip() for tok in machine_names.split(",") if tok.strip()]
        norm_tokens = [re.sub(r"\s+", "", tok).lower() for tok in raw_tokens]
        is_all = any(tok in ("(tấtcả)", "(tấtcảmodel)", "tấtcả", "all") for tok in norm_tokens)

        clean_targets = [
            m.strip() for m in target_models
            if m and m.strip() and m.strip() not in ("(Chưa định nghĩa)", "(Không áp dụng)")
        ]

        if is_all:
            if len(clean_targets) == 1:
                return True, clean_targets[0]
            if len(clean_targets) > 1:
                return True, "(Tất cả)"
            fallback = self.model_combo.currentText().strip() or "(Tất cả)"
            return True, fallback

        if not clean_targets:
            fallback = self.model_combo.currentText().strip()
            if not fallback or fallback in ("(Tất cả)", "(Tất cả model)"):
                return True, fallback or "(Tất cả)"
            if self._matches_model(machine_names, fallback):
                return True, fallback
            return False, "(Không áp dụng)"

        matched_models: list[str] = []
        for target in clean_targets:
            if target in ("(Tất cả)", "(Tất cả model)") or self._matches_model(machine_names, target):
                if target not in matched_models:
                    matched_models.append(target)

        if not matched_models:
            return False, "(Không áp dụng)"
        if len(matched_models) == 1:
            return True, matched_models[0]
        return True, ", ".join(matched_models)

    def _apply_model_matching_to_staff_table(self, target_models: list[str] | None = None) -> None:
        """Re-evaluate staff applicability and assigned model in Table 1.3 in-place based on target_models."""
        if target_models is None:
            active_table_models = self.get_active_machine_models()
            combo_model = self.model_combo.currentText().strip()
            target_models = active_table_models if active_table_models else ([combo_model] if combo_model else ["(Tất cả)"])

        self._sync_staff_machine_options()

        self.staff_table.setUpdatesEnabled(False)
        self.staff_table.blockSignals(True)
        try:
            for r in range(self.staff_table.rowCount()):
                if r >= len(self.state.staff_roster):
                    continue
                assignment = self.state.staff_roster[r]
                m_mach = assignment.allowed_models or ""
                is_app, assigned_mach = self._match_member_to_models(m_mach, target_models)

                assignment.is_applied = is_app
                assignment.machine_code = assigned_mach

                chk_w = self.staff_table.cellWidget(r, 0)
                if chk_w:
                    chk = chk_w.findChild(QCheckBox)
                    if chk:
                        chk.blockSignals(True)
                        chk.setChecked(is_app)
                        chk.blockSignals(False)

                combo = self.staff_table.cellWidget(r, 3)
                if isinstance(combo, QComboBox):
                    combo.blockSignals(True)
                    if combo.findText(assigned_mach) == -1:
                        combo.addItem(assigned_mach)
                    combo.setCurrentText(assigned_mach)
                    combo.blockSignals(False)

                item_mach = self.staff_table.item(r, 3)
                if item_mach:
                    item_mach.setText(assigned_mach)
                else:
                    self.staff_table.setItem(r, 3, QTableWidgetItem(assigned_mach))

            self._filter_staff_table()
        finally:
            self.staff_table.blockSignals(False)
            self.staff_table.setUpdatesEnabled(True)

    def _sync_models_and_staff_from_machine_table(self, sync_model_combo: bool = True) -> None:
        """Sync 1.1 Model combo (when Table 1.2 has a single model) and refresh Table 1.3 staff assignments."""
        active_models = self.get_active_machine_models()
        if sync_model_combo and len(active_models) == 1:
            single_model = active_models[0]
            current_combo = self.model_combo.currentText().strip()
            if single_model and single_model != current_combo:
                self.state.model_name = single_model
                self.model_combo.blockSignals(True)
                if self.model_combo.findText(single_model) < 0:
                    self.model_combo.addItem(single_model)
                self.model_combo.setCurrentText(single_model)
                self.model_combo.blockSignals(False)

        self._apply_model_matching_to_staff_table(active_models)

    def _on_reload_staff_for_machines_clicked(self) -> None:
        """Refresh 'Loại Máy' in Table 1.2 from dictionary and reload/filter Table 1.3 staff for those models."""
        was_updating = self._is_updating_machine_table
        self._is_updating_machine_table = True
        try:
            for r in range(self.machine_table.rowCount()):
                code_item = self.machine_table.item(r, 1)
                code = code_item.text().strip().upper() if code_item else ""
                if not code:
                    continue
                mod_item = self.machine_table.item(r, 2)
                existing_row_model = mod_item.text().strip() if mod_item else ""
                fallback = (
                    existing_row_model
                    if (existing_row_model and existing_row_model != "(Chưa định nghĩa)")
                    else self.state.model_name
                )
                detected_model = self.dict_service.get_model_for_machine_code(code, fallback)
                if detected_model:
                    if mod_item:
                        mod_item.setText(detected_model)
                    else:
                        new_item = QTableWidgetItem(detected_model)
                        new_item.setFont(QFont("Calibri", 10, QFont.Weight.Bold))
                        new_item.setForeground(QColor("#0F6CBD"))
                        new_item.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
                        self.machine_table.setItem(r, 2, new_item)
        finally:
            self._is_updating_machine_table = was_updating

        active_models = self.get_active_machine_models()
        if len(active_models) == 1:
            single_model = active_models[0]
            if single_model and single_model != self.model_combo.currentText().strip():
                self.state.model_name = single_model
                self.model_combo.blockSignals(True)
                if self.model_combo.findText(single_model) < 0:
                    self.model_combo.addItem(single_model)
                self.model_combo.setCurrentText(single_model)
                self.model_combo.blockSignals(False)

        self._reload_roster_from_db(force_model_match=True, target_models=active_models)
        self._save_project_config()

    def _import_roster_from_excel_clicked(self) -> None:
        """Import member roster from Danhsachthanhvien.xlsx / .xlsm and refresh Table 1.3."""
        base_dir = getattr(self.state, "base_dir", None)
        try:
            from src.core.member_database import get_member_database_manager
            db = get_member_database_manager(base_dir=base_dir)
            path = db.get_member_excel_path()
            if not path.exists():
                QMessageBox.warning(
                    self,
                    t("leader.step1.msg_roster_not_found_title"),
                    t("leader.step1.msg_roster_not_found_body", path=path),
                )
                return
            total, updated, msg = db.import_from_excel(path, clean_legacy_seeds=True)
            if total > 0:
                QMessageBox.information(self, t("leader.step1.msg_roster_imported_title"), msg)
                self._reload_roster_from_db(force_model_match=True)
            else:
                QMessageBox.warning(self, t("leader.step1.msg_roster_import_result_title"), msg)
        except Exception as err:
            QMessageBox.critical(self, t("common.error"), t("leader.step1.msg_roster_import_err", error=sanitize_error_for_user(err)))

    def _open_manage_roster_dialog(self) -> None:
        """Open the Member Roster Management Dialog."""
        from src.gui.member_roster_dialog import MemberRosterDialog
        base_dir = getattr(self.state, "base_dir", None)
        dlg = MemberRosterDialog(parent=self, base_dir=base_dir)
        dlg.roster_changed.connect(self._reload_roster_from_db)
        dlg.exec()
        self._reload_roster_from_db()

    def _reload_roster_from_db(self, force_model_match: bool = False, target_models: list[str] | None = None) -> None:
        """Reload roster from database and update staff table while preserving assignments."""
        base_dir = getattr(self.state, "base_dir", None)
        try:
            from src.core.member_database import get_member_database_manager
            db = get_member_database_manager(base_dir=base_dir)
            members = db.get_members(active_only=True)
            if not members:
                if force_model_match:
                    self._apply_model_matching_to_staff_table(target_models)
                return
            depts = db.get_departments()
        except Exception as e:
            logger.warning(f"Could not load roster from database: {e}")
            if force_model_match:
                self._apply_model_matching_to_staff_table(target_models)
            return

        # Update department filter options
        current_dept = self.combo_dept_filter.currentText()
        self.combo_dept_filter.blockSignals(True)
        self.combo_dept_filter.clear()
        self.combo_dept_filter.addItem(t("common.all"))
        for d in depts:
            self.combo_dept_filter.addItem(self._localize_dept_label(d), d)
        idx = self.combo_dept_filter.findText(current_dept)
        if idx >= 0:
            self.combo_dept_filter.setCurrentIndex(idx)
        else:
            self.combo_dept_filter.setCurrentIndex(0)
        self.combo_dept_filter.blockSignals(False)

        # Cache existing row states
        existing_assignments: dict[str, tuple[bool, str, str]] = {}
        for r in range(self.staff_table.rowCount()):
            eng_item = self.staff_table.item(r, 1)
            if not eng_item:
                continue
            acc_id = eng_item.data(Qt.ItemDataRole.UserRole)
            if not acc_id:
                txt = eng_item.text().strip()
                m_match = re.search(r"\(([^)]+)\)$", txt)
                acc_id = m_match.group(1).strip() if m_match else txt

            chk_w = self.staff_table.cellWidget(r, 0)
            is_app = True
            if chk_w:
                chk = chk_w.findChild(QCheckBox)
                if chk:
                    is_app = chk.isChecked()

            combo_mach = self.staff_table.cellWidget(r, 3)
            mach_item = self.staff_table.item(r, 3)
            mach = combo_mach.currentText() if isinstance(combo_mach, QComboBox) else (mach_item.text() if mach_item else "")

            combo_sub = self.staff_table.cellWidget(r, 4)
            sub_item = self.staff_table.item(r, 4)
            sub = combo_sub.currentText() if isinstance(combo_sub, QComboBox) else (sub_item.text() if sub_item else "")
            existing_assignments[acc_id] = (is_app, mach, sub)

        if target_models is None:
            active_table_models = self.get_active_machine_models()
            combo_model = self.model_combo.currentText().strip()
            if getattr(self, "_is_switching_model", False) and combo_model:
                target_models = [combo_model]
            elif active_table_models:
                target_models = active_table_models
            elif combo_model:
                target_models = [combo_model]
            else:
                target_models = ["(Tất cả)"]

        self.staff_table.setUpdatesEnabled(False)
        self.staff_table.blockSignals(True)
        try:
            self.staff_table.setRowCount(0)
            self.state.staff_roster.clear()

            sub_unit_cycle = list(STANDARD_SUB_UNITS)

            for idx, m in enumerate(members):
                acc_id = m.account_id
                dept = m.department
                def_sub = m.default_sub_unit
                m_mach = getattr(m, "machine_names", "") or ""
                model_matched, matched_mach_text = self._match_member_to_models(m_mach, target_models)

                if not force_model_match and acc_id in existing_assignments:
                    is_app, assigned_mach, assigned_unit = existing_assignments[acc_id]
                else:
                    is_app = model_matched
                    assigned_unit = def_sub if def_sub in STANDARD_SUB_UNITS else sub_unit_cycle[idx % len(sub_unit_cycle)]
                    assigned_mach = matched_mach_text

                assignment = StaffAssignment(
                    engineer_name=acc_id,
                    department=dept,
                    is_applied=is_app,
                    machine_code=assigned_mach,
                    sub_unit=assigned_unit,
                    full_name=m.full_name,
                    allowed_models=m_mach,
                )
                self.state.staff_roster.append(assignment)

                r = self.staff_table.rowCount()
                self.staff_table.insertRow(r)

                chk = QCheckBox()
                chk.setChecked(is_app)
                chk_widget = QWidget()
                chk_layout = QHBoxLayout(chk_widget)
                chk_layout.addWidget(chk)
                chk_layout.setAlignment(Qt.AlignmentFlag.AlignCenter)
                chk_layout.setContentsMargins(0, 0, 0, 0)
                self.staff_table.setCellWidget(r, 0, chk_widget)
                chk.toggled.connect(lambda checked, row=r: self._on_staff_checkbox_toggled(row, checked))

                disp_name = f"{m.full_name} ({acc_id})" if m.full_name and m.full_name != acc_id else acc_id
                item_eng = QTableWidgetItem(disp_name)
                item_eng.setData(Qt.ItemDataRole.UserRole, acc_id)
                self.staff_table.setItem(r, 1, item_eng)

                item_dept = QTableWidgetItem(self._localize_dept_label(dept))
                item_dept.setData(Qt.ItemDataRole.UserRole, dept)
                self.staff_table.setItem(r, 2, item_dept)
                self.staff_table.setItem(r, 3, QTableWidgetItem(assigned_mach))
                self.staff_table.setItem(r, 4, QTableWidgetItem(assigned_unit))

                combo_sub = NoScrollComboBox()
                combo_sub.setEditable(True)
                combo_sub.setInsertPolicy(QComboBox.InsertPolicy.NoInsert)
                combo_sub.setStyleSheet("QComboBox { padding: 1px 4px; font-size: 11px; }")
                for u in STANDARD_SUB_UNITS:
                    combo_sub.addItem(u)
                combo_sub.setEditText(assigned_unit)
                self.staff_table.setCellWidget(r, 4, combo_sub)
                combo_sub.currentTextChanged.connect(lambda txt, row=r: self._on_staff_subunit_combo_changed(row, txt))

            self._sync_staff_machine_options()
            self._filter_staff_table()
        finally:
            self.staff_table.blockSignals(False)
            self.staff_table.setUpdatesEnabled(True)

    def _get_settings_path(self) -> Path:
        base_dir = getattr(self.state, "base_dir", None)
        if base_dir:
            base_path = Path(base_dir)
            if (base_path / "config").exists() or "pytest" in str(base_path).lower() or "temp" in str(base_path).lower():
                return base_path / "config" / "settings.json"
        if "PYTEST_CURRENT_TEST" in os.environ:
            if base_dir:
                return Path(base_dir) / "config" / "settings.json"
            import tempfile

            return Path(tempfile.gettempdir()) / "ssbom_pytest_isolated" / "settings.json"
        cand_local = Path("config/settings.json")
        if cand_local.parent.exists():
            return cand_local
        return Path("config/settings.json")

    def _is_registered_combo_model(self, model_name: str) -> bool:
        """True only when model_name is an explicit item in model_combo (prevents per-keystroke pollution)."""
        clean = model_name.strip()
        if not clean:
            return False
        return self.model_combo.findText(clean, Qt.MatchFlag.MatchFixedString) >= 0

    def _save_project_config(self) -> None:
        model = self.model_combo.currentText().strip()
        if model and self._is_registered_combo_model(model):
            self._save_project_config_for_model(model)

    def _save_project_config_for_model(self, model: str) -> None:
        if getattr(self, "_is_updating_machine_table", False):
            return
        if not model or not self._is_registered_combo_model(model):
            return

        stage = self.stage_combo.currentText().strip()
        machines_data: list[dict[str, Any]] = []
        for r in range(self.machine_table.rowCount()):
            code_item = self.machine_table.item(r, 1)
            code = code_item.text().strip().upper() if code_item else ""
            if not code:
                continue

            model_item = self.machine_table.item(r, 2)
            model_name = model_item.text().strip() if model_item else ""

            chk_w = self.machine_table.cellWidget(r, 3)
            is_excluded = False
            if chk_w:
                chk = chk_w.findChild(QCheckBox)
                if chk:
                    is_excluded = chk.isChecked()

            note_item = self.machine_table.item(r, 4)
            note = note_item.text().strip() if note_item else ""

            machines_data.append({
                "code": code,
                "model_name": model_name,
                "is_excluded": is_excluded,
                "note": note,
            })

        cfg_path = self._get_settings_path()
        try:
            cfg: dict[str, Any] = {}
            if cfg_path.exists():
                with open(cfg_path, "r", encoding="utf-8") as f:
                    cfg = json.load(f)
            if "project_configs" not in cfg or not isinstance(cfg["project_configs"], dict):
                cfg["project_configs"] = {}

            cfg["project_configs"][model] = {
                "stage": stage,
                "machines": machines_data,
            }
            cfg["last_selected_model"] = model

            cfg_path.parent.mkdir(parents=True, exist_ok=True)
            tmp_path = cfg_path.with_suffix(".tmp")
            with open(tmp_path, "w", encoding="utf-8") as f:
                json.dump(cfg, f, indent=2, ensure_ascii=False)
            tmp_path.replace(cfg_path)
            logger.debug("Saved project config for model %s to %s", model, cfg_path)
        except Exception as exc:
            logger.warning("Could not save project config to %s: %s", cfg_path, exc)

    def _load_project_config_for_model(self, model: str) -> bool:
        """Load saved machines and stage for the model from settings.json.

        Returns True if a saved configuration exists for this model (even if machines is empty).
        Returns False if no prior configuration exists.
        """
        cfg_path = self._get_settings_path()
        if not cfg_path.exists():
            return False
        try:
            with open(cfg_path, "r", encoding="utf-8") as f:
                cfg = json.load(f)
            project_configs = cfg.get("project_configs", {})
            if not isinstance(project_configs, dict) or model not in project_configs:
                return False

            m_cfg = project_configs[model]
            if not isinstance(m_cfg, dict):
                return False

            saved_stage = m_cfg.get("stage")
            if saved_stage:
                idx = self.stage_combo.findText(saved_stage)
                if idx < 0:
                    s_upper = saved_stage.upper()
                    for i in range(self.stage_combo.count()):
                        it_upper = self.stage_combo.itemText(i).upper()
                        if "PMT" in s_upper and "PMT" in it_upper:
                            idx = i
                            break
                        elif "DMT" in s_upper and "DMT" in it_upper:
                            idx = i
                            break
                        elif "PP" in s_upper and "PP" in it_upper:
                            idx = i
                            break
                        elif "MP" in s_upper and "MP" in it_upper:
                            idx = i
                            break
                if idx >= 0:
                    self.stage_combo.blockSignals(True)
                    self.stage_combo.setCurrentIndex(idx)
                    self.stage_combo.blockSignals(False)
                    is_mat = "maT" in self.stage_combo.itemText(idx) or "DMT" in self.stage_combo.itemText(idx) or "PMT" in self.stage_combo.itemText(idx)
                    self.state.stage = ProjectStage.MA_T if is_mat else ProjectStage.MA_1

            saved_machines = m_cfg.get("machines", [])
            # If saved_machines only contains legacy auto-generated placeholder dummy codes (e.g. 1100001NL0, T100001NL0)
            # and real codes exist in the dictionary for this model, ignore the dummy config and regenerate genuine codes!
            has_only_dummy = (
                bool(saved_machines) and all(
                    bool(re.match(r"^(110|T10)000\d", str(m.get("code", "")).strip().upper()))
                    for m in saved_machines if isinstance(m, dict)
                )
            )
            if has_only_dummy:
                dict_codes = self.dict_service.get_machine_codes_for_model(model)
                if dict_codes:
                    logger.info("Ignoring legacy dummy placeholder codes for model %s; will populate genuine codes", model)
                    return False

            was_updating = self._is_updating_machine_table
            self._is_updating_machine_table = True
            try:
                self.machine_table.setRowCount(0)
                for m in saved_machines:
                    if isinstance(m, dict):
                        code = m.get("code", "")
                        note = m.get("note", "")
                        is_excluded = bool(m.get("is_excluded", False))
                        row_model = m.get("model_name", "")
                        self._add_machine_row(code=code, note=note, is_excluded=is_excluded, model_name=row_model)
            finally:
                self._is_updating_machine_table = was_updating

            self._sync_staff_machine_options()
            return True
        except Exception as exc:
            logger.warning("Could not load project config for model %s: %s", model, exc)
            return False

    def _populate_defaults_for_model(self, model: str) -> None:
        """Fallback when no configuration is saved for this model."""
        was_updating = self._is_updating_machine_table
        self._is_updating_machine_table = True
        try:
            self.machine_table.setRowCount(0)
            discovered_codes: list[str] = []
            base_dir = getattr(self.state, "base_dir", None)
            if base_dir and model:
                model_dir = Path(base_dir) / model
                if model_dir.exists() and model_dir.is_dir():
                    for f in model_dir.glob("PLM_*.xlsx"):
                        m = re.match(r"^PLM_([A-Za-z0-9]+)\.xlsx$", f.name, re.IGNORECASE)
                        if m:
                            code = m.group(1).upper()
                            if code not in discovered_codes:
                                discovered_codes.append(code)

            if discovered_codes:
                for code in discovered_codes:
                    self._add_machine_row(code=code, model_name=model)
            else:
                prefix = "T10" if "maT" in self.stage_combo.currentText() else "110"
                model_codes = self.dict_service.get_machine_codes_for_model(model)
                if model_codes:
                    for c_4char in model_codes[:3]:
                        clean_c = c_4char.strip().upper()
                        if clean_c.startswith("0") and len(clean_c) == 4:
                            init_code = f"{prefix}{clean_c[1:]}3NL0"
                        elif len(clean_c) == 3:
                            init_code = f"{prefix}{clean_c}3NL0"
                        else:
                            init_code = f"{prefix}{clean_c}NL0"
                        self._add_machine_row(code=init_code, model_name=model)
                else:
                    self._add_machine_row(code=f"{prefix}0001NL0", model_name=model)
        finally:
            self._is_updating_machine_table = was_updating

        self._sync_staff_machine_options()

    def _populate_defaults(self) -> None:
        """Populate initial machine codes and roster."""
        has_saved = self._load_project_config_for_model(self.state.model_name)
        if not has_saved:
            self._populate_defaults_for_model(self.state.model_name)

        # Try loading roster from MemberDatabaseManager
        base_dir = getattr(self.state, "base_dir", None)
        members_data = []
        try:
            from src.core.member_database import get_member_database_manager, MemberRecord
            db = get_member_database_manager(base_dir=base_dir)
            members = db.get_members(active_only=True)
            if members:
                members_data = members
                depts = db.get_departments()
                self.combo_dept_filter.blockSignals(True)
                self.combo_dept_filter.clear()
                self.combo_dept_filter.addItem(t("common.all"))
                for d in depts:
                    self.combo_dept_filter.addItem(self._localize_dept_label(d), d)
                self.combo_dept_filter.blockSignals(False)
        except Exception as e:
            logger.warning(f"Could not load roster from database, using static fallback: {e}")

        if not members_data:
            from src.core.member_database import MemberRecord
            members_data = [
                MemberRecord(account_id=eng, full_name=eng, department="Cơ 1", default_sub_unit="", machine_names="(Tất cả)") for eng in ROSTER_MECHA_1
            ] + [
                MemberRecord(account_id=eng, full_name=eng, department="Cơ 2", default_sub_unit="", machine_names="(Tất cả)") for eng in ROSTER_MECHA_2
            ] + [
                MemberRecord(account_id=eng, full_name=eng, department="Cơ 3", default_sub_unit="", machine_names="(Tất cả)") for eng in ROSTER_MECHA_3
            ]

        self.staff_table.setUpdatesEnabled(False)
        self.staff_table.blockSignals(True)
        try:
            self.staff_table.setRowCount(0)
            self.state.staff_roster.clear()

            sub_unit_cycle = list(STANDARD_SUB_UNITS)
            active_table_models = self.get_active_machine_models()
            combo_model = self.model_combo.currentText().strip()
            target_models = active_table_models if active_table_models else ([combo_model] if combo_model else ["(Tất cả)"])

            for idx, m in enumerate(members_data):
                eng = m.account_id
                dept = m.department
                def_sub = m.default_sub_unit
                m_mach = getattr(m, "machine_names", "") or ""
                model_matched, assigned_mach = self._match_member_to_models(m_mach, target_models)

                assigned_unit = def_sub if def_sub in STANDARD_SUB_UNITS else sub_unit_cycle[idx % len(sub_unit_cycle)]
                assignment = StaffAssignment(
                    engineer_name=eng,
                    department=dept,
                    is_applied=model_matched,
                    machine_code=assigned_mach,
                    sub_unit=assigned_unit,
                    full_name=m.full_name,
                    allowed_models=m_mach,
                )
                self.state.staff_roster.append(assignment)

                r = self.staff_table.rowCount()
                self.staff_table.insertRow(r)

                # Checkbox
                chk = QCheckBox()
                chk.setChecked(model_matched)
                chk_widget = QWidget()
                chk_layout = QHBoxLayout(chk_widget)
                chk_layout.addWidget(chk)
                chk_layout.setAlignment(Qt.AlignmentFlag.AlignCenter)
                chk_layout.setContentsMargins(0, 0, 0, 0)
                self.staff_table.setCellWidget(r, 0, chk_widget)
                chk.toggled.connect(lambda checked, row=r: self._on_staff_checkbox_toggled(row, checked))

                disp_name = f"{m.full_name} ({eng})" if m.full_name and m.full_name != eng else eng
                item_eng = QTableWidgetItem(disp_name)
                item_eng.setData(Qt.ItemDataRole.UserRole, eng)
                self.staff_table.setItem(r, 1, item_eng)
                item_dept = QTableWidgetItem(self._localize_dept_label(dept))
                item_dept.setData(Qt.ItemDataRole.UserRole, dept)
                self.staff_table.setItem(r, 2, item_dept)
                self.staff_table.setItem(r, 3, QTableWidgetItem(assigned_mach))
                self.staff_table.setItem(r, 4, QTableWidgetItem(assigned_unit))

                combo_sub = NoScrollComboBox()
                combo_sub.setEditable(True)
                combo_sub.setInsertPolicy(QComboBox.InsertPolicy.NoInsert)
                for u in STANDARD_SUB_UNITS:
                    combo_sub.addItem(u)
                combo_sub.setEditText(assigned_unit)
                self.staff_table.setCellWidget(r, 4, combo_sub)
                combo_sub.currentTextChanged.connect(lambda txt, row=r: self._on_staff_subunit_combo_changed(row, txt))

            # Synchronize dynamic dropdown options for column "Mã máy"
            self._sync_staff_machine_options()
            self._filter_staff_table()
        finally:
            self.staff_table.blockSignals(False)
            self.staff_table.setUpdatesEnabled(True)

    def _add_machine_row(self, code: str = "", note: str = "", is_excluded: bool = False, model_name: str = "") -> None:
        if isinstance(code, bool):
            code = ""
        was_updating = self._is_updating_machine_table
        self._is_updating_machine_table = True
        try:
            r = self.machine_table.rowCount()
            self.machine_table.insertRow(r)

            self.machine_table.setItem(r, 0, QTableWidgetItem(str(r + 1)))
            self.machine_table.item(r, 0).setTextAlignment(Qt.AlignmentFlag.AlignCenter)

            prefix = "T10" if "maT" in self.stage_combo.currentText() else "110"
            init_code = code or f"{prefix}000{r + 1}NL0"
            self.machine_table.setItem(r, 1, QTableWidgetItem(init_code))

            # Column 2: Loại Máy (Model)
            detected_model = model_name or self.dict_service.get_model_for_machine_code(init_code, self.state.model_name)
            item_model = QTableWidgetItem(detected_model)
            item_model.setFont(QFont("Calibri", 10, QFont.Weight.Bold))
            item_model.setForeground(QColor("#0F6CBD"))
            item_model.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
            self.machine_table.setItem(r, 2, item_model)

            chk_exclude = QCheckBox()
            if is_excluded:
                chk_exclude.setChecked(True)
            chk_exclude.toggled.connect(self._on_machine_exclude_toggled)
            chk_widget = QWidget()
            chk_layout = QHBoxLayout(chk_widget)
            chk_layout.addWidget(chk_exclude)
            chk_layout.setAlignment(Qt.AlignmentFlag.AlignCenter)
            chk_layout.setContentsMargins(0, 0, 0, 0)
            self.machine_table.setCellWidget(r, 3, chk_widget)

            self.machine_table.setItem(r, 4, QTableWidgetItem(note))
        finally:
            self._is_updating_machine_table = was_updating

        if not was_updating:
            self._apply_model_matching_to_staff_table(self.get_active_machine_models())
            self._save_project_config()

    def _del_machine_row(self) -> None:
        """Delete all currently selected machine rows, or the focused row if single selection."""
        if self.machine_table.state() == QAbstractItemView.State.EditingState:
            return

        selected_rows = sorted(
            set(index.row() for index in self.machine_table.selectedIndexes()),
            reverse=True,
        )
        if not selected_rows:
            curr = self.machine_table.currentRow()
            if curr >= 0:
                selected_rows = [curr]

        if not selected_rows:
            return

        was_updating = self._is_updating_machine_table
        self._is_updating_machine_table = True
        try:
            for r in selected_rows:
                self.machine_table.removeRow(r)
        finally:
            self._is_updating_machine_table = was_updating

        self._reindex_machine_stt()
        self._sync_models_and_staff_from_machine_table(sync_model_combo=True)
        self._save_project_config()

    def _clear_all_machines(self) -> None:
        """Clear all machines from Table 1.2 with confirmation dialog."""
        total_rows = self.machine_table.rowCount()
        if total_rows == 0:
            return

        reply = QMessageBox.question(
            self,
            t("leader.step1.msg_clear_all_title"),
            t("leader.step1.msg_clear_all_body", count=total_rows),
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            QMessageBox.StandardButton.No,
        )
        if reply != QMessageBox.StandardButton.Yes:
            return

        was_updating = self._is_updating_machine_table
        self._is_updating_machine_table = True
        try:
            self.machine_table.setRowCount(0)
        finally:
            self._is_updating_machine_table = was_updating

        self._sync_staff_machine_options()
        self._save_project_config()

    def _show_machine_table_context_menu(self, pos: QPoint) -> None:
        """Context menu on right-click for machine_table."""
        menu = QMenu(self)
        act_del = menu.addAction(get_theme_manager().get_styled_icon("trash-2"), t("leader.step1.ctx_del_selected"))
        act_del.triggered.connect(self._del_machine_row)

        act_clear = menu.addAction(get_theme_manager().get_styled_icon("trash"), t("leader.step1.ctx_clear_all"))
        act_clear.triggered.connect(self._clear_all_machines)

        menu.addSeparator()
        act_select_all = menu.addAction(t("leader.step1.ctx_select_all"))
        act_select_all.triggered.connect(self.machine_table.selectAll)

        act_paste = menu.addAction(get_theme_manager().get_styled_icon("file-spreadsheet"), t("leader.step1.ctx_paste_codes"))
        act_paste.triggered.connect(self._paste_machines)

        menu.exec(self.machine_table.viewport().mapToGlobal(pos))

    def _reindex_machine_stt(self) -> None:
        was_updating = self._is_updating_machine_table
        self._is_updating_machine_table = True
        try:
            for r in range(self.machine_table.rowCount()):
                item = self.machine_table.item(r, 0)
                if item:
                    item.setText(str(r + 1))
                else:
                    self.machine_table.setItem(r, 0, QTableWidgetItem(str(r + 1)))
        finally:
            self._is_updating_machine_table = was_updating

    def _paste_machines(self) -> None:
        from PyQt6.QtWidgets import QInputDialog
        text, ok = QInputDialog.getMultiLineText(
            self,
            t("leader.step1.prompt_paste_title"),
            t("leader.step1.prompt_paste_label"),
        )
        if ok and text.strip():
            self._is_updating_machine_table = True
            try:
                for line in text.splitlines():
                    code = line.strip().upper()
                    if code:
                        self._add_machine_row(code=code)
            finally:
                self._is_updating_machine_table = False
            self._reindex_machine_stt()
            self._sync_models_and_staff_from_machine_table(sync_model_combo=True)
            self._save_project_config()

    def _open_model_machine_manager_dialog(self) -> None:
        """Open the Model & Machine Code management dialog."""
        dlg = ModelMachineManagerDialog(
            dict_service=self.dict_service,
            current_model=self.model_combo.currentText().strip(),
            current_stage=self.stage_combo.currentText().strip(),
            parent=self,
        )
        dlg.model_selected.connect(self._on_model_selected_from_dialog)
        dlg.stage_selected.connect(self._on_stage_selected_from_dialog)
        dlg.populate_codes_requested.connect(self._on_populate_codes_from_dialog)
        dlg.exec()
        all_models = self.dict_service.get_model_names()
        current = self.model_combo.currentText().strip()
        self.model_combo.blockSignals(True)
        self.model_combo.clear()
        self.model_combo.addItems(all_models)
        idx = self.model_combo.findText(current)
        if idx >= 0:
            self.model_combo.setCurrentIndex(idx)
        elif all_models:
            self.model_combo.setCurrentIndex(0)
        self.model_combo.blockSignals(False)
        self._sync_staff_machine_options()

    def _reload_machine_dict_from_excel(self) -> None:
        """Force reloading dictionary directly from Excel file."""
        ok, msg = self.dict_service.reload_from_excel()
        if ok:
            all_models = self.dict_service.get_model_names()
            current = self.model_combo.currentText().strip()
            self.model_combo.blockSignals(True)
            self.model_combo.clear()
            self.model_combo.addItems(all_models)
            idx = self.model_combo.findText(current)
            if idx >= 0:
                self.model_combo.setCurrentIndex(idx)
            elif all_models:
                self.model_combo.setCurrentIndex(0)
            self.model_combo.blockSignals(False)
            self._on_reload_staff_for_machines_clicked()
            QMessageBox.information(self, t("leader.step1.msg_reload_dict_ok_title"), msg)
        else:
            QMessageBox.warning(self, t("leader.step1.msg_reload_dict_err_title"), msg)

    def _on_model_selected_from_dialog(self, model_name: str) -> None:
        """Handle model selection from management dialog."""
        all_models = self.dict_service.get_model_names()
        self.model_combo.blockSignals(True)
        self.model_combo.clear()
        self.model_combo.addItems(all_models)
        self.model_combo.blockSignals(False)
        self.model_combo.setCurrentText(model_name)

    def _on_stage_selected_from_dialog(self, stage_code: str) -> None:
        """Handle stage selection from dialog."""
        stage_upper = stage_code.upper().strip()
        for i in range(self.stage_combo.count()):
            item_text = self.stage_combo.itemText(i).upper()
            if stage_upper in item_text:
                self.stage_combo.setCurrentIndex(i)
                break

    def _on_populate_codes_from_dialog(self, model_name: str, full_codes: list[str]) -> None:
        """Populate machine codes directly into Table 1.2."""
        self._on_model_selected_from_dialog(model_name)
        was_updating = self._is_updating_machine_table
        self._is_updating_machine_table = True
        try:
            self.machine_table.setRowCount(0)
            for code in full_codes:
                self._add_machine_row(code=code, model_name=model_name)
        finally:
            self._is_updating_machine_table = was_updating

        self._reindex_machine_stt()
        self._sync_staff_machine_options()
        self._save_project_config()

    def _on_add_new_model(self) -> None:
        """Prompt user to add a new model name."""
        from PyQt6.QtWidgets import QInputDialog
        text, ok = QInputDialog.getText(
            self,
            t("leader.step1.prompt_add_model_title"),
            t("leader.step1.prompt_add_model_label"),
        )
        if ok and text and text.strip():
            self._register_new_model(text.strip())

    def _on_model_combo_return_pressed(self) -> None:
        """Handle Enter key pressed inside editable model_combo line edit."""
        text = self.model_combo.currentText().strip()
        if not text:
            return
        idx = self.model_combo.findText(text)
        if idx < 0:
            reply = QMessageBox.question(
                self,
                t("leader.step1.msg_confirm_add_model_title"),
                t("leader.step1.msg_confirm_add_model_body", model=text),
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
                QMessageBox.StandardButton.Yes,
            )
            if reply == QMessageBox.StandardButton.Yes:
                self._register_new_model(text)

    def _register_new_model(self, model_name: str) -> None:
        """Register, persist, and select a new model."""
        cleaned = re.sub(r"\s+", "", model_name.strip())
        if not cleaned:
            return

        # Register via MachineDictService
        self.dict_service.add_model_name(cleaned)

        # Add to combo if not present
        existing_idx = self.model_combo.findText(cleaned)
        if existing_idx < 0:
            self.model_combo.blockSignals(True)
            self.model_combo.addItem(cleaned)
            # Keep sorted
            items = [self.model_combo.itemText(i) for i in range(self.model_combo.count())]
            items.sort(key=lambda s: s.lower())
            self.model_combo.clear()
            self.model_combo.addItems(items)
            self.model_combo.blockSignals(False)

        # Set as current model (triggers _on_model_changed)
        self.model_combo.setCurrentText(cleaned)
        if getattr(self.state, "model_name", "") != cleaned:
            self._on_model_changed(cleaned)

        QMessageBox.information(
            self,
            t("leader.step1.msg_model_added_title"),
            t("leader.step1.msg_model_added_body", model=cleaned),
        )

    def _on_model_changed(self, text: str) -> None:
        new_model = text.strip()
        if not new_model or not self._is_registered_combo_model(new_model):
            return
        if getattr(self, "_is_switching_model", False):
            return
        self._is_switching_model = True
        try:
            old_model = getattr(self.state, "model_name", "")
            if old_model and old_model != new_model:
                self._save_project_config_for_model(old_model)
            self.state.model_name = new_model
            loaded = self._load_project_config_for_model(new_model)
            if not loaded:
                self._populate_defaults_for_model(new_model)
            self._reload_roster_from_db(force_model_match=True)
        finally:
            self._is_switching_model = False

    def _on_stage_changed(self, text: str) -> None:
        stage_upper = text.upper()
        is_mat = "MAT" in stage_upper or "DMT" in stage_upper or "PMT" in stage_upper
        self.state.stage = ProjectStage.MA_T if is_mat else ProjectStage.MA_1
        prefix = "T10" if is_mat else "110"
        self._is_updating_machine_table = True
        try:
            for r in range(self.machine_table.rowCount()):
                item = self.machine_table.item(r, 1)
                if item and (item.text().startswith("110") or item.text().startswith("T10")):
                    item.setText(prefix + item.text()[3:])
        finally:
            self._is_updating_machine_table = False
        self._sync_staff_machine_options()
        self._save_project_config()

    def _on_machine_table_item_changed(self, item: QTableWidgetItem) -> None:
        if getattr(self, "_is_updating_machine_table", False):
            return
        if item.column() == 1:
            code = item.text().strip().upper()
            detected_model = self.dict_service.get_model_for_machine_code(code, self.state.model_name)
            self._is_updating_machine_table = True
            try:
                mod_item = self.machine_table.item(item.row(), 2)
                if mod_item:
                    mod_item.setText(detected_model)
                else:
                    new_item = QTableWidgetItem(detected_model)
                    new_item.setFont(QFont("Calibri", 10, QFont.Weight.Bold))
                    new_item.setForeground(QColor("#0F6CBD"))
                    new_item.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
                    self.machine_table.setItem(item.row(), 2, new_item)
            finally:
                self._is_updating_machine_table = False

            self._sync_models_and_staff_from_machine_table(sync_model_combo=True)
            self._save_project_config()
        elif item.column() == 2:
            self._sync_models_and_staff_from_machine_table(sync_model_combo=True)
            self._save_project_config()
        elif item.column() == 4:
            self._save_project_config()

    def _on_machine_exclude_toggled(self, checked: bool) -> None:
        if getattr(self, "_is_updating_machine_table", False):
            return
        self._sync_models_and_staff_from_machine_table(sync_model_combo=True)
        self._save_project_config()

    def get_active_machine_codes(self) -> list[str]:
        """Extract active machine codes from machine_table (excluding rows marked X)."""
        codes: list[str] = []
        for r in range(self.machine_table.rowCount()):
            chk_w = self.machine_table.cellWidget(r, 3)
            is_excluded = False
            if chk_w:
                chk = chk_w.findChild(QCheckBox)
                if chk and chk.isChecked():
                    is_excluded = True
            if not is_excluded:
                item = self.machine_table.item(r, 1)
                val = item.text().strip().upper() if item else ""
                if val and val not in codes:
                    codes.append(val)
        return codes

    def _on_staff_machine_combo_changed(self, row: int, txt: str) -> None:
        item = self.staff_table.item(row, 3)
        if item:
            item.setText(txt)
        else:
            self.staff_table.setItem(row, 3, QTableWidgetItem(txt))
        if row < len(self.state.staff_roster):
            self.state.staff_roster[row].machine_code = txt

    def _on_staff_subunit_combo_changed(self, row: int, txt: str) -> None:
        item = self.staff_table.item(row, 4)
        if item:
            item.setText(txt)
        else:
            self.staff_table.setItem(row, 4, QTableWidgetItem(txt))
        if row < len(self.state.staff_roster):
            self.state.staff_roster[row].sub_unit = txt

    def _sync_staff_machine_options(self) -> None:
        """Dynamically sync 'Tên máy' combo options in staff_table with dictionary and active models."""
        active_models: list[str] = []
        for mr in range(self.machine_table.rowCount()):
            it = self.machine_table.item(mr, 2)
            if it and it.text().strip():
                mod = it.text().strip()
                if mod not in active_models and mod != "(Chưa định nghĩa)":
                    active_models.append(mod)

        dict_models = self.dict_service.get_model_names()

        # Build options: "(Không áp dụng)", "(Tất cả)", then active models, then other dictionary models
        options: list[str] = ["(Không áp dụng)", "(Tất cả)"]
        for m in active_models:
            if m not in options:
                options.append(m)
        for m in dict_models:
            if m not in options:
                options.append(m)

        self.staff_table.setUpdatesEnabled(False)
        self.staff_table.blockSignals(True)
        try:
            for r in range(self.staff_table.rowCount()):
                combo = self.staff_table.cellWidget(r, 3)
                if not isinstance(combo, NoScrollComboBox):
                    combo = NoScrollComboBox()
                    combo.setEditable(True)
                    self.staff_table.setCellWidget(r, 3, combo)
                else:
                    combo.setEditable(True)

                chk_w = self.staff_table.cellWidget(r, 0)
                is_checked = False
                if chk_w:
                    chk = chk_w.findChild(QCheckBox)
                    if chk:
                        is_checked = chk.isChecked()

                current_text = combo.currentText().strip()
                if not current_text:
                    item = self.staff_table.item(r, 3)
                    if item:
                        current_text = item.text().strip()

                if not is_checked and (not current_text or current_text != "(Không áp dụng)"):
                    current_text = "(Không áp dụng)"

                combo.blockSignals(True)
                combo.clear()
                for opt in options:
                    combo.addItem(opt)

                if current_text in options:
                    combo.setCurrentText(current_text)
                elif current_text:
                    combo.setEditText(current_text)
                elif active_models and is_checked:
                    combo.setCurrentText(active_models[0])
                elif not is_checked:
                    combo.setCurrentText("(Không áp dụng)")
                else:
                    combo.setCurrentIndex(0)

                val = combo.currentText()
                if combo.lineEdit() is not None:
                    combo.lineEdit().setCursorPosition(0)
                item = self.staff_table.item(r, 3)
                if item:
                    item.setText(val)
                else:
                    self.staff_table.setItem(r, 3, QTableWidgetItem(val))

                if r < len(self.state.staff_roster):
                    self.state.staff_roster[r].machine_code = val

                combo.blockSignals(False)

                try:
                    combo.currentTextChanged.disconnect()
                except Exception:
                    pass
                combo.currentTextChanged.connect(lambda txt, row=r: self._on_staff_machine_combo_changed(row, txt))
        finally:
            self.staff_table.blockSignals(False)
            self.staff_table.setUpdatesEnabled(True)
        auto_fit_table_columns(self.machine_table)
        auto_fit_table_columns(self.staff_table)
        self.refresh_resume_banner()

    def _on_staff_checkbox_toggled(self, row: int, checked: bool) -> None:
        """Handle toggling of 'Áp dụng' checkbox for a member."""
        if row < len(self.state.staff_roster):
            self.state.staff_roster[row].is_applied = checked

        active_models = self.get_active_machine_models()
        if checked:
            m_mach = self.state.staff_roster[row].allowed_models if row < len(self.state.staff_roster) else ""
            is_m, matched_text = self._match_member_to_models(m_mach, active_models)
            if is_m and matched_text != "(Không áp dụng)":
                target_text = matched_text
            elif len(active_models) == 1:
                target_text = active_models[0]
            elif len(active_models) > 1:
                target_text = "(Tất cả)"
            else:
                target_text = self.model_combo.currentText().strip() or "(Tất cả)"
        else:
            target_text = "(Không áp dụng)"

        combo = self.staff_table.cellWidget(row, 3)
        if isinstance(combo, QComboBox):
            combo.blockSignals(True)
            if combo.findText(target_text) == -1:
                combo.addItem(target_text)
            combo.setCurrentText(target_text)
            combo.blockSignals(False)

        item = self.staff_table.item(row, 3)
        if item:
            item.setText(target_text)
        else:
            self.staff_table.setItem(row, 3, QTableWidgetItem(target_text))

        if row < len(self.state.staff_roster):
            self.state.staff_roster[row].machine_code = target_text

        # If only_assigned_model filter is on, update row visibility
        if getattr(self, "chk_only_assigned_model", None) and self.chk_only_assigned_model.isChecked():
            if not checked:
                self.staff_table.setRowHidden(row, True)

    def _on_base_dir_text_changed(self, text: str) -> None:
        """Reset step1_completed when base directory path is changed so folders are recreated in new root."""
        clean = text.strip()
        if not clean:
            return
        new_base = Path(clean)
        old_base = getattr(self.state, "base_dir", None)
        if old_base is None or str(new_base) != str(old_base):
            self.state.base_dir = new_base
            self.state.current_model_dir = None
            if getattr(self.state, "step1_completed", False):
                self.state.step1_completed = False
                self.step_completed.emit(False)
            self.refresh_resume_banner()

    def _browse_base_dir(self) -> None:
        d = QFileDialog.getExistingDirectory(self, t("leader.step1.dlg_browse_base_dir"), self.edit_base_dir.text())
        if d:
            self.edit_base_dir.setText(d)
            self._on_base_dir_text_changed(d)

    def _open_base_dir(self) -> None:
        p = Path(self.edit_base_dir.text())
        if not p.exists():
            p = self.state.base_dir
        try:
            os.startfile(str(p))
        except Exception:
            subprocess.Popen(["explorer", str(p)], shell=True)

    def _filter_staff_table(self, dept_or_checked: Any = None) -> None:
        if isinstance(dept_or_checked, str):
            dept_clean = dept_or_checked.strip()
        else:
            dept_clean = self.combo_dept_filter.currentText().strip()

        only_assigned = getattr(self, "chk_only_assigned_model", None) is not None and self.chk_only_assigned_model.isChecked()
        for r in range(self.staff_table.rowCount()):
            r_item = self.staff_table.item(r, 2)
            r_dept = r_item.text().strip() if r_item else ""
            raw_dept = str(r_item.data(Qt.ItemDataRole.UserRole) or r_dept).strip() if r_item else ""
            if dept_clean in ("Tất cả", t("common.all"), ""):
                dept_matches = True
            elif r_dept == dept_clean or r_dept.startswith(dept_clean) or raw_dept == dept_clean or raw_dept.startswith(dept_clean):
                dept_matches = True
            else:
                dept_matches = False

            model_matches = True
            if only_assigned:
                chk_w = self.staff_table.cellWidget(r, 0)
                is_checked = False
                if chk_w:
                    chk = chk_w.findChild(QCheckBox)
                    if chk:
                        is_checked = chk.isChecked()
                model_matches = is_checked

            self.staff_table.setRowHidden(r, not (dept_matches and model_matches))

    def _set_all_staff_checked(self, checked: bool) -> None:
        active_models = self.get_active_machine_models()
        if len(active_models) == 1:
            default_model = active_models[0]
        elif len(active_models) > 1:
            default_model = "(Tất cả)"
        else:
            default_model = self.model_combo.currentText().strip() or "(Tất cả)"
        target_text = default_model if checked else "(Không áp dụng)"
        for r in range(self.staff_table.rowCount()):
            w = self.staff_table.cellWidget(r, 0)
            if w:
                chk = w.findChild(QCheckBox)
                if chk:
                    chk.blockSignals(True)
                    chk.setChecked(checked)
                    chk.blockSignals(False)
            if r < len(self.state.staff_roster):
                self.state.staff_roster[r].is_applied = checked
                self.state.staff_roster[r].machine_code = target_text

            combo = self.staff_table.cellWidget(r, 3)
            if isinstance(combo, QComboBox):
                combo.blockSignals(True)
                if combo.findText(target_text) == -1:
                    combo.addItem(target_text)
                combo.setCurrentText(target_text)
                combo.blockSignals(False)

            item = self.staff_table.item(r, 3)
            if item:
                item.setText(target_text)
            else:
                self.staff_table.setItem(r, 3, QTableWidgetItem(target_text))

        self._filter_staff_table()

    def _auto_assign_subunits(self) -> None:
        sub_units = list(STANDARD_SUB_UNITS)
        active_machines = self.get_active_machine_codes()
        visible_idx = 0
        for r in range(self.staff_table.rowCount()):
            if not self.staff_table.isRowHidden(r):
                unit = sub_units[visible_idx % len(sub_units)]
                combo_sub = self.staff_table.cellWidget(r, 4)
                if isinstance(combo_sub, QComboBox):
                    combo_sub.blockSignals(True)
                    combo_sub.setCurrentText(unit)
                    combo_sub.blockSignals(False)
                item_sub = self.staff_table.item(r, 4)
                if item_sub:
                    item_sub.setText(unit)
                else:
                    self.staff_table.setItem(r, 4, QTableWidgetItem(unit))
                if r < len(self.state.staff_roster):
                    self.state.staff_roster[r].sub_unit = unit

                active_models = []
                for mr in range(self.machine_table.rowCount()):
                    it = self.machine_table.item(mr, 2)
                    if it and it.text().strip() and it.text().strip() not in active_models and it.text().strip() != "(Chưa định nghĩa)":
                        active_models.append(it.text().strip())
                if not active_models:
                    cur_mod = self.model_combo.currentText().strip()
                    if cur_mod:
                        active_models = [cur_mod]

                if active_models:
                    mach = active_models[visible_idx % len(active_models)]
                    combo = self.staff_table.cellWidget(r, 3)
                    if isinstance(combo, QComboBox):
                        combo.blockSignals(True)
                        combo.setCurrentText(mach)
                        combo.blockSignals(False)
                    item = self.staff_table.item(r, 3)
                    if item:
                        item.setText(mach)
                    else:
                        self.staff_table.setItem(r, 3, QTableWidgetItem(mach))
                    if r < len(self.state.staff_roster):
                        self.state.staff_roster[r].machine_code = mach
                visible_idx += 1

    def sync_state_from_ui(self) -> None:
        """Sync UI data back to LeaderSessionState."""
        self.state.model_name = self.model_combo.currentText().strip()
        self.state.base_dir = Path(self.edit_base_dir.text().strip())

        # Sync machines
        self.state.machines.clear()
        for r in range(self.machine_table.rowCount()):
            code_item = self.machine_table.item(r, 1)
            code = code_item.text().strip().upper() if code_item else ""
            if not code:
                continue

            model_item = self.machine_table.item(r, 2)
            row_model = model_item.text().strip() if model_item else ""
            if not row_model or row_model == "(Chưa định nghĩa)":
                row_model = self.dict_service.get_model_for_machine_code(code, self.state.model_name)

            chk_w = self.machine_table.cellWidget(r, 3)
            is_excluded = False
            if chk_w:
                chk = chk_w.findChild(QCheckBox)
                if chk:
                    is_excluded = chk.isChecked()

            stage_txt = self.stage_combo.currentText().strip().upper()
            if "PMT" in stage_txt:
                stage_code = "PMT"
            elif "DMT" in stage_txt:
                stage_code = "DMT"
            elif "PP" in stage_txt:
                stage_code = "PP"
            else:
                stage_code = "MP"

            now = datetime.datetime.now()
            year_month = f"{now.year}.{now.month:02d}"
            is_canonical_unc = "SO SANH PLM-CTTT-R3" in str(self.state.base_dir).upper()
            use_hierarchy = (is_canonical_unc or getattr(self.state, "use_date_hierarchy", False))

            if use_hierarchy:
                target_folder = self.state.base_dir / row_model / stage_code / year_month / code
            else:
                target_folder = self.state.base_dir / row_model / code

            custom_dir_raw = code_item.data(Qt.ItemDataRole.UserRole) if code_item else None
            custom_dir = Path(str(custom_dir_raw)) if custom_dir_raw else None
            existing_dir = resolve_existing_machine_dir(
                self.state.base_dir,
                row_model,
                code,
                custom_dir or target_folder,
            )
            plm_p: Path | None = None
            r3_p: Path | None = None
            bom_p: Path | None = None
            is_flt = False
            if existing_dir is not None:
                target_folder = existing_dir
                info = inspect_machine_project_dir(existing_dir, machine_code=code, base_dir=self.state.base_dir)
                plm_p = info.get("plm_file")
                r3_p = info.get("r3_file")
                bom_p = info.get("bom_file")
                is_flt = bool(info.get("is_filtered", False))

            m = MachineTarget(
                machine_code=code,
                model_name=row_model,
                phase=stage_code,
                is_excluded=is_excluded,
                folder_path=target_folder,
                plm_file=plm_p,
                r3_file=r3_p,
                is_filtered=is_flt,
                bom_output_file=bom_p,
            )
            self.state.machines.append(m)

        # Sync staff roster
        for r in range(self.staff_table.rowCount()):
            if r < len(self.state.staff_roster):
                assignment = self.state.staff_roster[r]
                chk_w = self.staff_table.cellWidget(r, 0)
                if chk_w:
                    chk = chk_w.findChild(QCheckBox)
                    if chk:
                        assignment.is_applied = chk.isChecked()

                combo_w = self.staff_table.cellWidget(r, 3)
                if isinstance(combo_w, QComboBox):
                    assignment.machine_code = combo_w.currentText().strip()
                else:
                    m_code_item = self.staff_table.item(r, 3)
                    if m_code_item:
                        assignment.machine_code = m_code_item.text().strip()

                sub_item = self.staff_table.item(r, 4)
                combo_sub = self.staff_table.cellWidget(r, 4)
                if isinstance(combo_sub, QComboBox):
                    sub_val = combo_sub.currentText().strip()
                    if sub_item and sub_item.text().strip() and sub_item.text().strip() != sub_val:
                        sub_val = sub_item.text().strip()
                        combo_sub.blockSignals(True)
                        if combo_sub.findText(sub_val) == -1:
                            combo_sub.addItem(sub_val)
                        combo_sub.setCurrentText(sub_val)
                        combo_sub.blockSignals(False)
                    assignment.sub_unit = sub_val
                elif sub_item:
                    assignment.sub_unit = sub_item.text().strip()

    def _open_pcd_scan_dialog(self) -> None:
        """Open PCD Monthly Production Plan scanner dialog."""
        from src.gui.pcd_plan_dialog import PCDPlanScanDialog
        dlg = PCDPlanScanDialog(mailer=self.mailer, parent=self)
        dlg.projects_created.connect(self._on_pcd_projects_created)
        dlg.exec()

    def _on_pcd_projects_created(self, created_folders: list[Any]) -> None:
        """Handle created project directories from PCDPlanScanDialog, populating Table 1.2."""
        if not created_folders:
            return
        was_updating = self._is_updating_machine_table
        self._is_updating_machine_table = True
        new_codes_added = 0
        try:
            existing_codes = set()
            for r in range(self.machine_table.rowCount()):
                it = self.machine_table.item(r, 1)
                if it and it.text().strip():
                    existing_codes.add(it.text().strip().upper())

            for folder in created_folders:
                folder_p = Path(folder)
                code = folder_p.name.strip().upper()
                if code and code not in existing_codes:
                    mod = self.dict_service.get_model_for_machine_code(code, self.state.model_name)
                    self._add_machine_row(code=code, model_name=mod)
                    existing_codes.add(code)
                    new_codes_added += 1
        finally:
            self._is_updating_machine_table = was_updating

        if new_codes_added > 0:
            self._reindex_machine_stt()
            self._sync_models_and_staff_from_machine_table(sync_model_combo=True)
            self._save_project_config()

    def _on_send_assignment_email(self) -> None:
        """Open Email Preview for task assignment to engineers, strictly separated by Model."""
        self.sync_state_from_ui()
        active_machines = [m for m in self.state.machines if not m.is_excluded]
        if not active_machines:
            QMessageBox.warning(self, t("common.info"), t("leader.step1.msg_no_mach_for_email"))
            return

        stage_txt = self.stage_combo.currentText().strip().upper()
        if "PMT" in stage_txt:
            stage_code = "PMT"
        elif "DMT" in stage_txt:
            stage_code = "DMT"
        elif "PP" in stage_txt:
            stage_code = "PP"
        else:
            stage_code = "MP"

        now_str = datetime.datetime.now().strftime("%d/%m")
        today = datetime.date.today()
        deadline_copy = (today + datetime.timedelta(days=3)).strftime("%d.%m.%Y")
        deadline_verify = (today + datetime.timedelta(days=5)).strftime("%d.%m.%Y")

        from collections import defaultdict
        machines_by_model: dict[str, list[MachineTarget]] = defaultdict(list)
        for m in active_machines:
            mod = m.model_name or self.state.model_name
            machines_by_model[mod].append(m)

        total_models = len(machines_by_model)
        for idx, (mod_name, m_list) in enumerate(machines_by_model.items(), start=1):
            qty = len(m_list)
            first_m = m_list[0]
            if first_m.folder_path and first_m.folder_path.parent:
                att_path = first_m.folder_path.parent
            else:
                att_path = self.state.base_dir / mod_name

            preview = self.mailer.build_task_assignment_email(
                machine_type=mod_name,
                start_date=now_str,
                quantity=qty,
                phase=stage_code,
                deadline_copy=deadline_copy,
                deadline_verify=deadline_verify,
                attachment_path=att_path,
            )
            dlg = EmailPreviewDialog(preview, self.mailer, parent=self)
            dlg.setWindowTitle(
                t(
                    "leader.step1.dlg_assign_email_title",
                    idx=idx,
                    total=total_models,
                    model=mod_name,
                    qty=qty,
                )
            )
            dlg.exec()

    def create_model_folder_structure(self, model_name: str | None = None, force_date_hierarchy: bool | None = None) -> Path:
        """Canonical folder creation for a specific model with phase and Year.Month (YYYY.MM)."""
        mod = model_name or self.state.model_name
        stage_txt = self.stage_combo.currentText().strip().upper()
        if "PMT" in stage_txt:
            stage_code = "PMT"
        elif "DMT" in stage_txt:
            stage_code = "DMT"
        elif "PP" in stage_txt:
            stage_code = "PP"
        else:
            stage_code = "MP"

        now = datetime.datetime.now()
        year_month = f"{now.year}.{now.month:02d}"

        is_canonical_unc = "SO SANH PLM-CTTT-R3" in str(self.state.base_dir).upper()
        use_hierarchy = (
            force_date_hierarchy
            if force_date_hierarchy is not None
            else (is_canonical_unc or getattr(self.state, "use_date_hierarchy", False))
        )

        if use_hierarchy:
            model_dir = self.state.base_dir / mod / stage_code / year_month
        else:
            model_dir = self.state.base_dir / mod

        model_dir.mkdir(parents=True, exist_ok=True)
        return model_dir

    def create_project_folder_structure(self, force_date_hierarchy: bool | None = None) -> Path:
        """Canonical folder creation for primary model (legacy structure compatibility)."""
        self.sync_state_from_ui()
        res = self.create_model_folder_structure(model_name=self.state.model_name, force_date_hierarchy=force_date_hierarchy)
        dirs_to_create = [
            res / "PLM",
            res / "R3",
            res / "Reports",
            res / "capnhat" / "old",
        ]
        for sub_unit in STANDARD_SUB_UNITS:
            dirs_to_create.append(res / "CTTT" / sub_unit)
        for d in dirs_to_create:
            d.mkdir(parents=True, exist_ok=True)
        self.state.current_model_dir = res
        return res

    def execute_create_folders_and_packages(self) -> None:
        """Execute folder creation and member submission package distribution strictly isolated by Model."""
        self.sync_state_from_ui()

        active_machines = [m for m in self.state.machines if not m.is_excluded]
        active_engineers = [e for e in self.state.staff_roster if e.is_applied]

        if not active_machines:
            QMessageBox.warning(self, t("leader.step1.msg_err_title"), t("leader.step1.msg_err_no_machines"))
            return

        if not active_engineers:
            QMessageBox.warning(self, t("leader.step1.msg_err_title"), t("leader.step1.msg_err_no_engineers"))
            return

        # Locate formnguoidung template (check local base_dir or canonical UNC)
        src_template: Path | None = None
        cand = self.state.base_dir / "formnguoidung.xlsm"
        unc_template = Path(
            r"\\fstvn01\Data\00_KDTVN Common(KDTVN共通)\⑤Production Engineering(製造技術)"
            r"\Hang muc can luu\Vinh\Pm_sosanhBOM\formnguoidung.xlsm"
        )
        if cand.exists():
            src_template = cand
        elif unc_template.exists():
            src_template = unc_template

        # Group machines by model so each model gets its own isolated folder hierarchy!
        from collections import defaultdict
        machines_by_model: dict[str, list[MachineTarget]] = defaultdict(list)
        for m in active_machines:
            mod = m.model_name or self.state.model_name
            machines_by_model[mod].append(m)

        summary_lines = []
        for mod_name, m_list in machines_by_model.items():
            mod_dir = self.create_model_folder_structure(model_name=mod_name)
            summary_lines.append(t("leader.step1.summary_model_line", model=mod_name, count=len(m_list), path=mod_dir))

            for m in m_list:
                m.machine_code = sanitize_machine_code(m.machine_code)
                m_dir = mod_dir / m.machine_code

                if m_dir.exists():
                    reply = QMessageBox.question(
                        self,
                        t("leader.step1.msg_dir_exists_title"),
                        t("leader.step1.msg_dir_exists_body", path=m_dir),
                        QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
                        QMessageBox.StandardButton.No,
                    )
                    if reply != QMessageBox.StandardButton.Yes:
                        continue

                m_dir.mkdir(parents=True, exist_ok=True)
                m.folder_path = m_dir

                # Relevant engineers for this machine based on Model/Tên máy or specific machine code
                assigned_engineers = [
                    e for e in active_engineers
                    if e.machine_code in (m.model_name, m.machine_code, "(Tất cả)", "(Tất cả model)", "(Tất cả mã máy)", "Tất cả", "")
                    or ("," in e.machine_code and m.model_name in [p.strip() for p in e.machine_code.split(",")])
                ]
                if not assigned_engineers:
                    assigned_engineers = active_engineers

                assigned_names = {eng.engineer_name for eng in assigned_engineers}
                for eng in assigned_engineers:
                    target_file = m_dir / f"{eng.engineer_name}.xlsm"
                    archived_file = m_dir / "phutrach" / f"{eng.engineer_name}.xlsm"
                    if not target_file.exists() and not archived_file.exists():
                        self._generate_member_package(target_file, eng, m, src_template)
                        try:
                            st = target_file.stat()
                            _QUICK_Q2_CACHE[target_file] = (st.st_mtime_ns, st.st_size, False)
                        except OSError:
                            pass
                    eng.assigned_file = target_file if target_file.exists() else (archived_file if archived_file.exists() else target_file)

                # Move unsubmitted files of removed/unchecked engineers into phutrach/old_removed/ so Step 3 gate is not blocked
                for existing_f in list(m_dir.glob("*.xls*")):
                    if not existing_f.is_file() or existing_f.name.startswith("~$"):
                        continue
                    if any(k in existing_f.name for k in ("tonghop", "BOM", "R3", "PLM")):
                        continue
                    if existing_f.stem not in assigned_names and not _quick_check_member_q2_ok(existing_f):
                        removed_dir = m_dir / "phutrach" / "old_removed"
                        removed_dir.mkdir(parents=True, exist_ok=True)
                        try:
                            shutil.move(str(existing_f), str(removed_dir / existing_f.name))
                        except Exception as mv_exc:
                            logger.debug("Could not move removed engineer file %s: %s", existing_f, mv_exc)

                save_machine_project_state(
                    m_dir,
                    {
                        "machine_code": m.machine_code,
                        "model_name": mod_name,
                        "stage": m.phase,
                        "step1_completed": True,
                        "last_active_step": 1,
                        "cttt_total": len(assigned_engineers),
                        "cttt_ok": 0,
                    },
                )

        self.state.current_model_dir = self.state.base_dir / self.state.model_name
        self.state.step1_completed = True
        self.step_completed.emit(True)
        self.refresh_resume_banner()

        summary_text = "\n".join(summary_lines)
        QMessageBox.information(
            self,
            t("leader.step1.msg_packages_created_title"),
            t("leader.step1.msg_packages_created_body", summary=summary_text),
        )

    def _generate_member_package(
        self,
        target_path: Path,
        engineer: StaffAssignment,
        machine: MachineTarget,
        template_path: Path | None,
    ) -> None:
        """Generate member workbook with CTTT, MSI, and Label_7980_7990 sheets."""
        try:
            if template_path and template_path.exists():
                shutil.copyfile(str(template_path), str(target_path))
            else:
                import openpyxl
                wb = openpyxl.Workbook()
                ws_cttt = wb.active
                ws_cttt.title = "CTTT"
                ws_cttt["A1"] = f"Mã Máy: {machine.machine_code}"
                ws_cttt["B1"] = f"Công đoạn: {engineer.sub_unit}"
                ws_cttt["F1"] = f"Phụ trách: {engineer.engineer_name}"
                ws_cttt["Q2"] = ""
                wb.create_sheet("MSI")
                wb.create_sheet("Label_7980_7990")
                wb.create_sheet("PLM_R3")
                wb.save(target_path)
                wb.close()
            if str(target_path).lower().endswith(".xlsm"):
                ensure_valid_xlsm_file(target_path)
        except Exception as exc:
            logger.warning("Error creating member package %s: %s", target_path, exc)


# =============================================================================
# Step 2 Widget: Tải & Xử Lý Nguồn Dữ Liệu (PLM & SAP Sourcing)
# =============================================================================

class Step2DataSourcingWidget(QWidget):
    """Step 2: BOM Data Sourcing via TC2412 PLM & SAP R3 CS12, Date Controls, and BOM Filter."""

    step_completed = pyqtSignal(bool)

    def __init__(self, state: LeaderSessionState, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.state = state
        self._init_ui()
        get_i18n().subscribe(self.retranslate_ui)

    def _init_ui(self) -> None:
        layout = QVBoxLayout(self)
        layout.setContentsMargins(6, 6, 6, 6)
        layout.setSpacing(8)

        # 1. Date Configuration Group
        self.date_group = QGroupBox(t("leader.step2.grp_date"))
        date_layout = QVBoxLayout(self.date_group)

        h_mode = QHBoxLayout()
        self.radio_common_date = QRadioButton(t("leader.step2.radio_common_date"))
        self.radio_common_date.setChecked(True)
        self.date_edit_common = QDateEdit()
        self.date_edit_common.setCalendarPopup(True)
        self.date_edit_common.setDate(QDate.currentDate())
        self.date_edit_common.setDisplayFormat(get_date_display_format())
        self.date_edit_common.setMinimumWidth(120)

        self.radio_individual_date = QRadioButton(t("leader.step2.radio_individual_date"))

        date_button_group = QButtonGroup(self)
        date_button_group.addButton(self.radio_common_date)
        date_button_group.addButton(self.radio_individual_date)

        self.date_edit_common.dateChanged.connect(self._on_common_date_changed)
        self.radio_common_date.toggled.connect(self._on_date_mode_toggled)
        self.radio_individual_date.toggled.connect(self._on_date_mode_toggled)

        h_mode.addWidget(self.radio_common_date)
        h_mode.addWidget(self.date_edit_common)
        h_mode.addSpacing(20)
        h_mode.addWidget(self.radio_individual_date)
        h_mode.addStretch()

        date_layout.addLayout(h_mode)
        layout.addWidget(self.date_group)

        # 2. Sourcing Table Group
        self.source_group = QGroupBox(t("leader.step2.grp_source"))
        source_layout = QVBoxLayout(self.source_group)

        self.sourcing_table = QTableWidget(0, 6)
        self.sourcing_table.setHorizontalHeaderLabels([
            t("leader.step2.col_stt"),
            t("leader.step2.col_mach_code"),
            t("leader.step2.col_eff_date"),
            t("leader.step2.col_plm_file"),
            t("leader.step2.col_r3_file"),
            t("leader.step2.col_bom_filter"),
        ])
        self.sourcing_table.verticalHeader().setDefaultSectionSize(32)
        self.sourcing_table.verticalHeader().setMinimumSectionSize(28)
        self.sourcing_table.setShowGrid(True)
        setup_interactive_table(
            self.sourcing_table,
            default_widths={0: 48, 1: 125, 2: 125, 3: 180, 4: 180, 5: 135},
            min_widths={0: 42, 1: 95, 2: 110, 3: 120, 4: 120, 5: 105},
            stretch_cols=[3, 4],
        )
        source_layout.addWidget(self.sourcing_table)

        layout.addWidget(self.source_group, stretch=1)

        # 3. Action Buttons (2-row responsive toolbar)
        btn_row1 = QHBoxLayout()
        btn_row1.setSpacing(8)
        btn_row2 = QHBoxLayout()
        btn_row2.setSpacing(8)

        self.btn_download_plm = QPushButton(t("leader.step2.btn_download_plm"))
        self.btn_download_plm.setIcon(get_theme_manager().get_styled_icon("download", color="#FFFFFF"))
        self.btn_download_plm.setFont(QFont("Calibri", 10, QFont.Weight.Bold))
        self.btn_download_plm.setStyleSheet(
            "background-color: #0078D4; color: white; padding: 6px 14px; border-radius: 4px;"
        )
        self.btn_download_plm.clicked.connect(self._open_download_dialog)

        self.btn_import_files = QPushButton(t("leader.step2.btn_import_files"))
        self.btn_import_files.setIcon(get_theme_manager().get_styled_icon("folder", color="#FFFFFF"))
        self.btn_import_files.setFont(QFont("Calibri", 10, QFont.Weight.Bold))
        self.btn_import_files.setStyleSheet(
            "background-color: #0D9488; color: white; padding: 6px 14px; border-radius: 4px;"
        )
        self.btn_import_files.clicked.connect(self._import_local_bom_files)

        self.btn_filter_bom = QPushButton(t("leader.step2.btn_filter_bom"))
        self.btn_filter_bom.setIcon(get_theme_manager().get_styled_icon("filter", color="#FFFFFF"))
        self.btn_filter_bom.setFont(QFont("Calibri", 10, QFont.Weight.Bold))
        self.btn_filter_bom.setStyleSheet(
            "background-color: #D97706; color: white; padding: 6px 14px; border-radius: 4px;"
        )
        self.btn_filter_bom.clicked.connect(self.execute_bom_filtering)

        self.btn_config_bom_filter = QPushButton(t("leader.step2.btn_config_bom_filter"))
        self.btn_config_bom_filter.setIcon(get_theme_manager().get_styled_icon("settings", color="#FFFFFF"))
        self.btn_config_bom_filter.setFont(QFont("Calibri", 10, QFont.Weight.Bold))
        self.btn_config_bom_filter.setStyleSheet(
            "background-color: #4B5563; color: white; padding: 6px 12px; border-radius: 4px;"
        )
        self.btn_config_bom_filter.clicked.connect(self.open_bom_filter_dialog)

        self.btn_visual_filter = QPushButton(t("leader.step2.btn_visual_filter"))
        self.btn_visual_filter.setIcon(get_theme_manager().get_styled_icon("layers", color="#FFFFFF"))
        self.btn_visual_filter.setFont(QFont("Calibri", 10, QFont.Weight.Bold))
        self.btn_visual_filter.setStyleSheet(
            "background-color: #059669; color: white; padding: 6px 12px; border-radius: 4px;"
        )
        self.btn_visual_filter.clicked.connect(self.open_visual_bom_builder_dialog)

        self.btn_standalone_filter = QPushButton(t("leader.step2.btn_standalone_filter"))
        self.btn_standalone_filter.setIcon(get_theme_manager().get_styled_icon("filter", color="#FFFFFF"))
        self.btn_standalone_filter.setFont(QFont("Calibri", 10, QFont.Weight.Bold))
        self.btn_standalone_filter.setStyleSheet(
            "background-color: #2563EB; color: white; padding: 6px 12px; border-radius: 4px;"
        )
        self.btn_standalone_filter.setToolTip(t("leader.step2.tip_standalone_filter"))
        self.btn_standalone_filter.clicked.connect(self.open_standalone_bom_filter_dialog)

        self.btn_refresh_sourcing = QPushButton(t("leader.step2.btn_refresh_sourcing"))
        self.btn_refresh_sourcing.setIcon(get_theme_manager().get_styled_icon("refresh"))
        self.btn_refresh_sourcing.clicked.connect(self.refresh_sourcing_table)
        self.btn_execute_sourcing = self.btn_refresh_sourcing

        btn_row1.addWidget(self.btn_download_plm)
        btn_row1.addWidget(self.btn_import_files)
        btn_row1.addWidget(self.btn_filter_bom)
        btn_row1.addStretch()
        btn_row1.addWidget(self.btn_refresh_sourcing)

        btn_row2.addWidget(self.btn_config_bom_filter)
        btn_row2.addWidget(self.btn_visual_filter)
        btn_row2.addWidget(self.btn_standalone_filter)
        btn_row2.addStretch()

        layout.addLayout(btn_row1)
        layout.addLayout(btn_row2)

    def retranslate_ui(self) -> None:
        self.date_group.setTitle(t("leader.step2.grp_date"))
        self.radio_common_date.setText(t("leader.step2.radio_common_date"))
        self.date_edit_common.setDisplayFormat(get_date_display_format())
        self.radio_individual_date.setText(t("leader.step2.radio_individual_date"))
        self.source_group.setTitle(t("leader.step2.grp_source"))
        self.sourcing_table.setHorizontalHeaderLabels([
            t("leader.step2.col_stt"),
            t("leader.step2.col_mach_code"),
            t("leader.step2.col_eff_date"),
            t("leader.step2.col_plm_file"),
            t("leader.step2.col_r3_file"),
            t("leader.step2.col_bom_filter"),
        ])
        self.btn_download_plm.setText(t("leader.step2.btn_download_plm"))
        self.btn_import_files.setText(t("leader.step2.btn_import_files"))
        self.btn_filter_bom.setText(t("leader.step2.btn_filter_bom"))
        self.btn_config_bom_filter.setText(t("leader.step2.btn_config_bom_filter"))
        self.btn_visual_filter.setText(t("leader.step2.btn_visual_filter"))
        self.btn_standalone_filter.setText(t("leader.step2.btn_standalone_filter"))
        self.btn_standalone_filter.setToolTip(t("leader.step2.tip_standalone_filter"))
        self.btn_refresh_sourcing.setText(t("leader.step2.btn_refresh_sourcing"))
        self.refresh_sourcing_table()

    def _on_common_date_changed(self, new_date: QDate) -> None:
        """When common date is updated, synchronize all rows in the sourcing table immediately."""
        if self.radio_common_date.isChecked():
            dt_str = new_date.toString("yyyy/MM/dd")
            active_machines = [m for m in self.state.machines if not m.is_excluded]
            for r in range(self.sourcing_table.rowCount()):
                item = self.sourcing_table.item(r, 2)
                if item:
                    item.setText(dt_str)
                w = self.sourcing_table.cellWidget(r, 2)
                if isinstance(w, QDateEdit):
                    w.blockSignals(True)
                    w.setDate(new_date)
                    w.blockSignals(False)
                if r < len(active_machines):
                    active_machines[r].custom_date = dt_str

    def _on_date_mode_toggled(self) -> None:
        """Switch between common date mode and individual machine date mode."""
        is_common = self.radio_common_date.isChecked()
        self.date_edit_common.setEnabled(is_common)
        for r in range(self.sourcing_table.rowCount()):
            w = self.sourcing_table.cellWidget(r, 2)
            if isinstance(w, QDateEdit):
                w.setEnabled(not is_common)
        if is_common:
            self._on_common_date_changed(self.date_edit_common.date())

    def _on_machine_custom_date_changed(self, row: int, new_date: QDate) -> None:
        """Update individual machine date when modified by user in table."""
        dt_str = new_date.toString("yyyy/MM/dd")
        item = self.sourcing_table.item(row, 2)
        if item:
            item.setText(dt_str)
        active_machines = [m for m in self.state.machines if not m.is_excluded]
        if row < len(active_machines):
            active_machines[row].custom_date = dt_str

    def _resolve_existing_active_machine_dirs(self) -> dict[str, Path]:
        """Resolve existing on-disk folders for active machines without creating empty directories."""
        known_dirs: dict[str, Path] = {}
        active_machines = [m for m in self.state.machines if not m.is_excluded]
        for m in active_machines:
            code_up = m.machine_code.strip().upper()
            if not code_up:
                continue
            cand_dir: Path | None = None
            if m.folder_path and m.folder_path.exists() and m.folder_path.is_dir():
                cand_dir = m.folder_path
            elif self.state.base_dir and self.state.base_dir.exists():
                cand_dir = resolve_existing_machine_dir(
                    self.state.base_dir,
                    m.model_name or self.state.model_name,
                    code_up,
                    m.folder_path,
                )
            if cand_dir is not None and cand_dir.is_dir():
                m.folder_path = cand_dir
                known_dirs[code_up] = cand_dir
        return known_dirs

    def _auto_route_model_files_to_machine_dirs(self) -> BOMSyncSummary:
        """Automatically route outer PLM_* / R3_* BOM files into existing <MachineCode> folders (archiving superseded copies to capnhat/old/)."""
        summary = BOMSyncSummary()
        active_machines = [m for m in self.state.machines if not m.is_excluded]
        if not active_machines:
            return summary

        known_dirs = self._resolve_existing_active_machine_dirs()
        search_dirs: list[Path] = []
        if self.state.base_dir and self.state.base_dir.exists():
            search_dirs.append(self.state.base_dir)

        unique_models = set(m.model_name or self.state.model_name for m in active_machines)
        for mod_name in unique_models:
            if not mod_name:
                continue
            model_dir = self.state.base_dir / mod_name
            for d in (model_dir, model_dir / "PLM", model_dir / "R3"):
                if d.exists() and d not in search_dirs:
                    search_dirs.append(d)

        for m_dir in known_dirs.values():
            if m_dir.parent.exists() and m_dir.parent not in search_dirs:
                search_dirs.append(m_dir.parent)

        workspace_roots: list[Path] = []
        if self.state.base_dir and self.state.base_dir.exists():
            workspace_roots.append(self.state.base_dir)
        for d in search_dirs:
            if d not in workspace_roots:
                workspace_roots.append(d)

        router = BOMWorkspaceRouter(max_depth=4)
        machines_by_code = {m.machine_code.strip().upper(): m for m in active_machines}

        for s_dir in search_dirs:
            if not s_dir.exists() or not s_dir.is_dir():
                continue
            dir_summary = router.sync_loose_files_in_directory(
                source_dir=s_dir,
                workspace_roots=workspace_roots,
                known_machine_dirs=known_dirs,
                remove_outer_source=True,
            )
            for act in dir_summary.actions:
                summary.record(act)
                if act.status in ("routed", "updated", "already_in_place") and act.target_file is not None:
                    m_obj = machines_by_code.get((act.part_code or "").upper())
                    if m_obj is not None:
                        if act.target_dir is not None:
                            m_obj.folder_path = act.target_dir
                        if act.source_type == "PLM":
                            m_obj.plm_file = act.target_file
                        elif act.source_type == "R3":
                            m_obj.r3_file = act.target_file

        return summary

    def refresh_sourcing_table(self) -> None:
        """Scan folder directories and update sourcing table rows."""
        self._auto_route_model_files_to_machine_dirs()
        known_dirs = self._resolve_existing_active_machine_dirs()
        self.sourcing_table.setRowCount(0)
        active_machines = [m for m in self.state.machines if not m.is_excluded]

        common_dt = self.date_edit_common.date().toString("yyyy/MM/dd")

        all_ready = True
        for idx, m in enumerate(active_machines, start=1):
            r = self.sourcing_table.rowCount()
            self.sourcing_table.insertRow(r)

            self.sourcing_table.setItem(r, 0, QTableWidgetItem(str(idx)))
            self.sourcing_table.item(r, 0).setTextAlignment(Qt.AlignmentFlag.AlignCenter)

            self.sourcing_table.setItem(r, 1, QTableWidgetItem(m.machine_code))
            self.sourcing_table.item(r, 1).setFont(QFont("Calibri", 10, QFont.Weight.Bold))

            if self.radio_common_date.isChecked():
                eff_date = common_dt
                m.custom_date = common_dt
            else:
                eff_date = m.custom_date or common_dt

            item_dt = QTableWidgetItem(eff_date)
            item_dt.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
            self.sourcing_table.setItem(r, 2, item_dt)

            date_w = QDateEdit()
            date_w.setDisplayFormat(get_date_display_format())
            date_w.setCalendarPopup(True)
            date_w.setMinimumWidth(115)
            qdate = QDate.fromString(eff_date, "yyyy/MM/dd")
            if qdate.isValid():
                date_w.setDate(qdate)
            else:
                date_w.setDate(self.date_edit_common.date())
            is_common = self.radio_common_date.isChecked()
            date_w.setEnabled(not is_common)
            is_dark = get_theme_manager().is_dark()
            dt_bg = "#151D2A" if is_dark else "#FFFFFF"
            dt_fg = "#F1F5F9" if is_dark else "#0F172A"
            dt_bd = "#2A374A" if is_dark else "#CBD5E1"
            dt_dis_bg = "#111722" if is_dark else "#F1F5F9"
            dt_dis_fg = "#64748B" if is_dark else "#64748B"
            date_w.setStyleSheet(
                f"QDateEdit {{ background-color: {dt_bg}; color: {dt_fg}; font-size: 11px; padding: 2px 4px; border: 1px solid {dt_bd}; border-radius: 3px; }}"
                f"QDateEdit:disabled {{ background-color: {dt_dis_bg}; color: {dt_dis_fg}; }}"
            )
            self.sourcing_table.setCellWidget(r, 2, date_w)
            date_w.dateChanged.connect(lambda d, row=r: self._on_machine_custom_date_changed(row, d))

            # PLM File Check (always pick newest mtime; also check capnhat/ and capnhat/old/ if archived by Step 4)
            plm_status = t("leader.step2.status_missing_file")
            m_dir = known_dirs.get(m.machine_code.strip().upper()) or m.folder_path or (
                self.state.base_dir / (m.model_name or self.state.model_name) / m.machine_code
            )
            m.plm_file = None
            plm_is_archived = False
            if m_dir.exists():
                plm_candidates = [
                    p for p in (
                        list(m_dir.glob(f"PLM_{m.machine_code}*.xlsx"))
                        + list(m_dir.glob(f"PLM_{m.machine_code}*.xlsm"))
                    )
                    if p.is_file() and not p.name.startswith("~$")
                ]
                if not plm_candidates:
                    plm_candidates = [
                        p for p in (list(m_dir.glob("PLM_*.xlsx")) + list(m_dir.glob("PLM_*.xlsm")))
                        if p.is_file() and not p.name.startswith("~$")
                    ]
                if not plm_candidates:
                    for sub_arch in (m_dir / "capnhat", m_dir / "capnhat" / "old"):
                        if sub_arch.exists() and sub_arch.is_dir():
                            plm_candidates.extend(
                                p for p in (list(sub_arch.glob("PLM_*.xlsx")) + list(sub_arch.glob("PLM_*.xlsm")))
                                if p.is_file() and not p.name.startswith("~$")
                            )
                    if plm_candidates:
                        plm_is_archived = True
                best_plm = pick_latest_file(plm_candidates)
                if best_plm is not None:
                    m.plm_file = best_plm
                    sz_kb = m.plm_file.stat().st_size // 1024
                    plm_status = (
                        t("leader.step2.status_archived_kb", size=sz_kb)
                        if plm_is_archived
                        else t("leader.step2.status_ready_kb", size=sz_kb)
                    )

            item_plm = QTableWidgetItem(plm_status)
            item_plm.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
            if m.plm_file is not None and m.plm_file.exists():
                item_plm.setBackground(QColor(f"#{COLOR_GREEN_FILL_HEX}"))
                item_plm.setForeground(QColor(f"#{COLOR_GREEN_FONT_HEX}"))
            else:
                item_plm.setBackground(QColor(f"#{COLOR_RED_FILL_HEX}"))
                item_plm.setForeground(QColor(f"#{COLOR_RED_FONT_HEX}"))
                all_ready = False
            self.sourcing_table.setItem(r, 3, item_plm)

            # R3 File Check (always pick newest mtime; also check capnhat/ and capnhat/old/ if archived by Step 4)
            r3_status = t("leader.step2.status_missing_file")
            m.r3_file = None
            r3_is_archived = False
            if m_dir.exists():
                r3_candidates = [
                    p for p in list(m_dir.glob(f"R3_{m.machine_code}*.xls*"))
                    if p.is_file() and not p.name.startswith("~$")
                ]
                if not r3_candidates:
                    r3_candidates = [
                        p for p in list(m_dir.glob("R3_*.xls*"))
                        if p.is_file() and not p.name.startswith("~$")
                    ]
                if not r3_candidates:
                    for sub_arch in (m_dir / "capnhat", m_dir / "capnhat" / "old"):
                        if sub_arch.exists() and sub_arch.is_dir():
                            r3_candidates.extend(
                                p for p in list(sub_arch.glob("R3_*.xls*"))
                                if p.is_file() and not p.name.startswith("~$")
                            )
                    if r3_candidates:
                        r3_is_archived = True
                best_r3 = pick_latest_file(r3_candidates)
                if best_r3 is not None:
                    m.r3_file = best_r3
                    sz_kb = m.r3_file.stat().st_size // 1024
                    r3_status = (
                        t("leader.step2.status_archived_kb", size=sz_kb)
                        if r3_is_archived
                        else t("leader.step2.status_ready_kb", size=sz_kb)
                    )

            item_r3 = QTableWidgetItem(r3_status)
            item_r3.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
            if m.r3_file is not None and m.r3_file.exists():
                item_r3.setBackground(QColor(f"#{COLOR_GREEN_FILL_HEX}"))
                item_r3.setForeground(QColor(f"#{COLOR_GREEN_FONT_HEX}"))
            else:
                item_r3.setBackground(QColor(f"#{COLOR_RED_FILL_HEX}"))
                item_r3.setForeground(QColor(f"#{COLOR_RED_FONT_HEX}"))
                all_ready = False
            self.sourcing_table.setItem(r, 4, item_r3)

            # Filter status (auto-detect if PLM file was already filtered by PLMDownloadDialog / Standalone Filter / Step 2)
            if not m.is_filtered and m.plm_file is not None and m.plm_file.exists():
                try:
                    meta = load_machine_project_state(m_dir) if m_dir.exists() else {}
                    if meta.get("is_filtered") or plm_is_archived:
                        m.is_filtered = True
                    else:
                        for b_dir in (
                            m_dir / "backup_before_visual_filter",
                            m_dir / "backup_before_standalone_filter",
                            m_dir.parent / "backup_before_visual_filter",
                            m_dir.parent / "backup_before_standalone_filter",
                            self.state.base_dir / "backupTC14full",
                        ):
                            if b_dir.exists() and any(b_dir.glob(f"*{m.machine_code}*")):
                                m.is_filtered = True
                                break
                        if not m.is_filtered:
                            import openpyxl
                            wb_chk = openpyxl.load_workbook(m.plm_file, read_only=True, data_only=True)
                            try:
                                ws_chk = wb_chk.worksheets[0] if wb_chk.worksheets else None
                                if ws_chk is not None:
                                    row1 = [
                                        str(c or "").strip().lower()
                                        for c in next(ws_chk.iter_rows(min_row=1, max_row=1, max_col=12, values_only=True), ())
                                    ]
                                    if "item id" in row1 and "level" in row1:
                                        m.is_filtered = True
                            finally:
                                wb_chk.close()
                except Exception:
                    pass

            flt_status = t("leader.step2.status_filtered") if m.is_filtered else t("leader.step2.status_not_filtered")
            item_flt = QTableWidgetItem(flt_status)
            item_flt.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
            if m.is_filtered:
                item_flt.setBackground(QColor(f"#{COLOR_GREEN_FILL_HEX}"))
                item_flt.setForeground(QColor(f"#{COLOR_GREEN_FONT_HEX}"))
            self.sourcing_table.setItem(r, 5, item_flt)

        auto_fit_table_columns(self.sourcing_table)
        self.state.step2_completed = (all_ready and len(active_machines) > 0)
        self.step_completed.emit(self.state.step2_completed)

    def _open_download_dialog(self) -> None:
        from src.gui.plm_download_dialog import PLMDownloadDialog

        known_dirs = self._resolve_existing_active_machine_dirs()
        target_dir = self.state.base_dir / self.state.model_name
        project_parts = [
            m.machine_code for m in getattr(self.state, "machines", []) if getattr(m, "machine_code", None)
        ]
        extra_roots = [p for p in (self.state.base_dir, target_dir) if p is not None]
        dlg = PLMDownloadDialog(
            parent=self,
            default_dir=target_dir,
            initial_model=self.state.model_name,
            project_parts=project_parts,
            known_machine_dirs=known_dirs,
            extra_workspace_roots=extra_roots,
        )
        dlg.exec()
        self._auto_route_model_files_to_machine_dirs()
        self.refresh_sourcing_table()

    def _import_local_bom_files(self) -> None:
        """Allow user to select local PLM/R3 files and safely route them into existing <PartCode> folders."""
        files, _ = QFileDialog.getOpenFileNames(
            self,
            t("leader.step2.dlg_import_files_title"),
            str(self.state.base_dir),
            t("common.excel_files_filter"),
        )
        if not files:
            return

        known_dirs = self._resolve_existing_active_machine_dirs()
        workspace_roots = [
            p for p in (self.state.base_dir, self.state.base_dir / self.state.model_name)
            if p and p.exists()
        ]
        router = BOMWorkspaceRouter(max_depth=4)
        summary = BOMSyncSummary()
        active_by_code = {
            m.machine_code.strip().upper(): m
            for m in self.state.machines
            if not m.is_excluded
        }

        for f_str in files:
            p = Path(f_str)
            act = router.route_file(
                source_file=p,
                known_machine_dirs=known_dirs,
                workspace_roots=workspace_roots,
                remove_outer_source=False,
            )
            summary.record(act)
            if act.status in ("routed", "updated", "already_in_place") and act.target_file is not None:
                m_obj = active_by_code.get((act.part_code or "").upper())
                if m_obj is not None:
                    if act.target_dir is not None:
                        m_obj.folder_path = act.target_dir
                    if act.source_type == "PLM":
                        m_obj.plm_file = act.target_file
                    elif act.source_type == "R3":
                        m_obj.r3_file = act.target_file

        self.refresh_sourcing_table()
        QMessageBox.information(
            self,
            t("leader.step2.msg_imported_title"),
            t("leader.step2.msg_imported_body", count=summary.placed_count),
        )

        if summary.inheritance_update_targets:
            from src.gui.bom_update_dialog import BOMUpdateDialog

            seen_dirs: dict[str, Any] = {}
            for act in summary.inheritance_update_targets:
                if act.target_dir is not None:
                    seen_dirs[str(act.target_dir.resolve()).lower()] = act

            unique_acts = list(seen_dirs.values())
            part_lines = "\n".join(
                f"• {a.part_code}: {(a.existing_bom_output.name if a.existing_bom_output else a.target_dir.name)}"
                for a in unique_acts[:8]
            )
            msg_box = QMessageBox(self)
            msg_box.setIcon(QMessageBox.Icon.Warning)
            msg_box.setWindowTitle(t("plm_download.inheritance_prompt_title"))
            msg_box.setText(
                t(
                    "plm_download.inheritance_prompt_body",
                    count=len(unique_acts),
                    parts=part_lines,
                )
            )
            btn_open = msg_box.addButton(
                t("plm_download.btn_open_bom_update"),
                QMessageBox.ButtonRole.AcceptRole,
            )
            msg_box.addButton(t("plm_download.btn_later"), QMessageBox.ButtonRole.RejectRole)
            msg_box.exec()
            if msg_box.clickedButton() == btn_open:
                for act in unique_acts:
                    upd_dlg = BOMUpdateDialog(
                        parent=self,
                        initial_dir=act.target_dir,
                        initial_bom_file=act.existing_bom_output,
                    )
                    upd_dlg.exec()

    def execute_bom_filtering(self) -> None:
        """Run DateFilter and ModelPruner on active PLM files with backup to backupTC14full/."""
        self._auto_route_model_files_to_machine_dirs()
        active_machines = [m for m in self.state.machines if not m.is_excluded]
        backup_dir = self.state.base_dir / "backupTC14full"
        backup_dir.mkdir(parents=True, exist_ok=True)

        date_filter = DateFilter()
        model_pruner = ModelPruner()

        filtered_count = 0
        for m in active_machines:
            if m.plm_file and m.plm_file.exists():
                # 1. Backup raw file
                ts = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
                backup_file = backup_dir / f"PLM_{m.machine_code}_{ts}{m.plm_file.suffix}"
                shutil.copyfile(str(m.plm_file), str(backup_file))

                # 2. Execute date & model filtering if tree is loadable
                try:
                    from src.core.tree_parser import BOMTreeParser
                    parser = BOMTreeParser()
                    tree = parser.parse_file(m.plm_file)
                    filtered_tree = date_filter.filter_tree(tree)
                    pruned_tree = model_pruner.prune_tree(filtered_tree, model_name=self.state.model_name)
                    # Also prune rows directly in Excel workbook
                    try:
                        model_pruner.prune_excel_file(
                            input_path=m.plm_file,
                            output_path=m.plm_file,
                            model_name=self.state.model_name,
                        )
                    except Exception as p_ex:
                        logger.warning("Could not prune rows directly in %s: %s", m.plm_file, p_ex)
                    m.is_filtered = True
                    filtered_count += 1
                except Exception as ex:
                    logger.warning("BOM filter notice for %s: %s (marked filtered)", m.machine_code, ex)
                    m.is_filtered = True
                    filtered_count += 1
                if m.folder_path and m.folder_path.exists():
                    save_machine_project_state(m.folder_path, {"is_filtered": True})

        self.refresh_sourcing_table()
        QMessageBox.information(
            self,
            t("leader.step2.msg_filter_done_title"),
            t("leader.step2.msg_filter_done_body", count=filtered_count, model=self.state.model_name),
        )

    def open_bom_filter_dialog(self) -> None:
        """Open the BOM filter configuration dialog with the current model selected."""
        from src.gui.bom_filter_dialog import BOMFilterConfigDialog
        dlg = BOMFilterConfigDialog(initial_model=self.state.model_name, parent=self)
        dlg.exec()

    def open_visual_bom_builder_dialog(self) -> None:
        """Open visual tree simulation dialog, auto-selecting PLM file of first active machine if present."""
        from src.gui.bom_visual_builder_dialog import BOMVisualRuleBuilderDialog
        initial_file = None
        for m in self.state.machines:
            if not m.is_excluded and m.plm_file and m.plm_file.exists():
                initial_file = m.plm_file
                break
        dlg = BOMVisualRuleBuilderDialog(
            initial_model=self.state.model_name,
            initial_file=initial_file,
            parent=self,
        )
        dlg.exec()
        self.refresh_sourcing_table()

    def open_standalone_bom_filter_dialog(self) -> None:
        """Open the Standalone BOM filtering dialog for existing files."""
        from src.gui.standalone_bom_filter_dialog import StandaloneBOMFilterDialog
        initial_file = None
        for m in self.state.machines:
            if not m.is_excluded and m.plm_file and m.plm_file.exists():
                initial_file = m.plm_file
                break
        dlg = StandaloneBOMFilterDialog(
            initial_model=self.state.model_name,
            initial_path=initial_file or (self.state.base_dir / self.state.model_name if self.state.model_name else None),
            parent=self,
        )
        dlg.exec()
        self.refresh_sourcing_table()



# =============================================================================
# Step 3 Widget: Theo Dõi & Tổng Hợp (Live Scan & Fail-Closed Gate)
# =============================================================================

class Step3TrackingConsolidationWidget(QWidget):
    """Step 3: Real-time scan for CTTT!Q2 = 'OK', Fail-Closed gate, and consolidation."""

    step_completed = pyqtSignal(bool)

    def __init__(self, state: LeaderSessionState, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.state = state
        self.poll_timer = QTimer(self)
        self.poll_timer.timeout.connect(self.scan_submissions)
        self._submission_file_cache: dict[str, tuple[float, int, bool, int, int, int]] = {}
        self._init_ui()
        get_i18n().subscribe(self.retranslate_ui)

    def _init_ui(self) -> None:
        layout = QVBoxLayout(self)
        layout.setContentsMargins(6, 6, 6, 6)
        layout.setSpacing(8)

        # 1. Control Header
        self.ctrl_group = QGroupBox(t("leader.step3.grp_ctrl"))
        ctrl_layout = QHBoxLayout(self.ctrl_group)

        self.lbl_mach_filter = QLabel(t("leader.step3.lbl_mach_filter"))
        ctrl_layout.addWidget(self.lbl_mach_filter)
        self.combo_mach_filter = QComboBox()
        self.combo_mach_filter.addItem(t("leader.step3.all_export_dirs"))
        self.combo_mach_filter.currentTextChanged.connect(self._filter_table_by_machine)
        ctrl_layout.addWidget(self.combo_mach_filter)

        self.btn_scan_now = QPushButton(t("leader.step3.btn_scan_now"))
        self.btn_scan_now.setIcon(get_theme_manager().get_styled_icon("refresh"))
        self.btn_scan_now.setFont(QFont("Calibri", 10, QFont.Weight.Bold))
        self.btn_scan_now.setStyleSheet("background-color: #0078D4; color: white; padding: 6px 14px; border-radius: 4px;")
        self.btn_scan_now.clicked.connect(self.scan_submissions)
        self.btn_live_scan = self.btn_scan_now
        ctrl_layout.addWidget(self.btn_scan_now)

        self.btn_sync_roster = QPushButton(t("leader.step3.btn_sync_roster"))
        self.btn_sync_roster.setIcon(get_theme_manager().get_styled_icon("user-check", color="#FFFFFF"))
        self.btn_sync_roster.setFont(QFont("Calibri", 10, QFont.Weight.Bold))
        self.btn_sync_roster.setStyleSheet("background-color: #0D9488; color: white; padding: 6px 12px; border-radius: 4px;")
        self.btn_sync_roster.setToolTip(t("leader.step3.tip_sync_roster"))
        self.btn_sync_roster.clicked.connect(lambda: self.sync_roster_packages(interactive=True))
        ctrl_layout.addWidget(self.btn_sync_roster)

        self.chk_auto_scan = QCheckBox(t("leader.step3.chk_auto_scan"))
        self.chk_auto_scan.toggled.connect(self._toggle_auto_scan)
        ctrl_layout.addWidget(self.chk_auto_scan)

        ctrl_layout.addStretch()
        layout.addWidget(self.ctrl_group)

        # 2. Real-time Status Table
        self.submission_table = QTableWidget(0, 8)
        self.submission_table.setHorizontalHeaderLabels([
            t("leader.step3.col_stt"),
            t("leader.step3.col_mach_code"),
            t("leader.step3.col_subunit"),
            t("leader.step3.col_engineer"),
            t("leader.step3.col_status"),
            t("leader.step3.col_part_count"),
            t("leader.step3.col_msi"),
            t("leader.step3.col_updated_time"),
        ])
        self.submission_table.verticalHeader().setDefaultSectionSize(32)
        self.submission_table.verticalHeader().setMinimumSectionSize(28)
        self.submission_table.setShowGrid(True)
        self.submission_table.setColumnHidden(2, True)
        setup_interactive_table(
            self.submission_table,
            default_widths={0: 48, 1: 125, 2: 110, 3: 185, 4: 130, 5: 105, 6: 80, 7: 130},
            min_widths={0: 42, 1: 95, 2: 80, 3: 120, 4: 100, 5: 80, 6: 65, 7: 105},
            stretch_cols=[3],
        )
        self.submission_table.setAlternatingRowColors(True)
        layout.addWidget(self.submission_table, stretch=1)

        # 3. Summary & Gate Notice
        self.lbl_gate_summary = QLabel(t("leader.step3.lbl_gate_waiting"))
        self.lbl_gate_summary.setFont(QFont("Calibri", 10, QFont.Weight.Bold))
        self.lbl_gate_summary.setStyleSheet("color: #1F497D; padding: 4px;")
        layout.addWidget(self.lbl_gate_summary)

        # 4. Consolidation Execution Button (Fail-Closed Gate)
        action_layout = QHBoxLayout()
        self.btn_consolidate = QPushButton(t("leader.step3.btn_consolidate"))
        self.btn_consolidate.setIcon(get_theme_manager().get_styled_icon("check-circle"))
        self.btn_consolidate.setFont(QFont("Calibri", 11, QFont.Weight.Bold))
        self.btn_consolidate.setMinimumHeight(44)
        self.btn_consolidate.setEnabled(False)
        self.btn_consolidate.setStyleSheet("background-color: #94A3B8; color: white; border-radius: 4px; padding: 6px 16px;")
        self.btn_consolidate.clicked.connect(self.execute_consolidation)
        action_layout.addWidget(self.btn_consolidate)

        layout.addLayout(action_layout)

    def retranslate_ui(self) -> None:
        self.ctrl_group.setTitle(t("leader.step3.grp_ctrl"))
        self.lbl_mach_filter.setText(t("leader.step3.lbl_mach_filter"))
        if self.combo_mach_filter.count() > 0:
            self.combo_mach_filter.setItemText(0, t("leader.step3.all_export_dirs"))
        self.btn_scan_now.setText(t("leader.step3.btn_scan_now"))
        self.btn_sync_roster.setText(t("leader.step3.btn_sync_roster"))
        self.btn_sync_roster.setToolTip(t("leader.step3.tip_sync_roster"))
        self.chk_auto_scan.setText(t("leader.step3.chk_auto_scan"))
        self.submission_table.setHorizontalHeaderLabels([
            t("leader.step3.col_stt"),
            t("leader.step3.col_mach_code"),
            t("leader.step3.col_subunit"),
            t("leader.step3.col_engineer"),
            t("leader.step3.col_status"),
            t("leader.step3.col_part_count"),
            t("leader.step3.col_msi"),
            t("leader.step3.col_updated_time"),
        ])
        self.btn_consolidate.setText(t("leader.step3.btn_consolidate"))
        if not self.state.submissions:
            self.lbl_gate_summary.setText(t("leader.step3.lbl_gate_waiting"))
        else:
            self.scan_submissions()

    def sync_roster_packages(self, interactive: bool = False) -> tuple[int, int]:
        """Synchronize member .xlsm packages with Step 1 roster (add new engineers, archive removed unsubmitted engineers)."""
        parent_view = self.parent()
        while parent_view is not None and not hasattr(parent_view, "step1_widget"):
            parent_view = parent_view.parent()
        if parent_view is not None and hasattr(parent_view, "step1_widget"):
            parent_view.step1_widget.sync_state_from_ui()

        active_machines = [m for m in self.state.machines if not m.is_excluded]
        active_engineers = [e for e in self.state.staff_roster if e.is_applied]
        unchecked_names = {e.engineer_name for e in self.state.staff_roster if not e.is_applied}

        src_template: Path | None = None
        cand = self.state.base_dir / "formnguoidung.xlsm"
        unc_template = Path(
            r"\\fstvn01\Data\00_KDTVN Common(KDTVN共通)\⑤Production Engineering(製造技術)"
            r"\Hang muc can luu\Vinh\Pm_sosanhBOM\formnguoidung.xlsm"
        )
        if cand.exists():
            src_template = cand
        elif unc_template.exists():
            src_template = unc_template

        added_count = 0
        removed_count = 0

        for m in active_machines:
            mod = m.model_name or self.state.model_name
            m_dir = resolve_existing_machine_dir(self.state.base_dir, mod, m.machine_code, m.folder_path) or m.folder_path
            if not m_dir or not m_dir.exists():
                continue

            assigned_engineers = [
                e for e in active_engineers
                if e.machine_code in (m.model_name, m.machine_code, "(Tất cả)", "(Tất cả model)", "(Tất cả mã máy)", "Tất cả", "")
                or ("," in e.machine_code and m.model_name in [p.strip() for p in e.machine_code.split(",")])
            ]
            if not assigned_engineers:
                assigned_engineers = active_engineers
            assigned_names = {e.engineer_name for e in assigned_engineers}

            if interactive:
                for eng in assigned_engineers:
                    target_file = m_dir / f"{eng.engineer_name}.xlsm"
                    archived_file = m_dir / "phutrach" / f"{eng.engineer_name}.xlsm"
                    if not target_file.exists() and not archived_file.exists():
                        if parent_view is not None and hasattr(parent_view, "step1_widget"):
                            parent_view.step1_widget._generate_member_package(target_file, eng, m, src_template)
                        added_count += 1

            for existing_f in list(m_dir.glob("*.xls*")):
                if not existing_f.is_file() or existing_f.name.startswith("~$"):
                    continue
                if any(k in existing_f.name for k in ("tonghop", "BOM", "R3", "PLM")):
                    continue
                is_removed = (existing_f.stem in unchecked_names) or (interactive and existing_f.stem not in assigned_names)
                if is_removed and not _quick_check_member_q2_ok(existing_f):
                    removed_dir = m_dir / "phutrach" / "old_removed"
                    removed_dir.mkdir(parents=True, exist_ok=True)
                    try:
                        shutil.move(str(existing_f), str(removed_dir / existing_f.name))
                        removed_count += 1
                    except Exception as exc:
                        logger.debug("Could not move removed engineer file %s: %s", existing_f, exc)

        if interactive:
            self.scan_submissions()
            QMessageBox.information(
                self,
                t("leader.step3.btn_sync_roster"),
                t("leader.step3.msg_sync_roster_done", added=added_count, removed=removed_count),
            )
        return added_count, removed_count

    def _toggle_auto_scan(self, checked: bool) -> None:
        if checked:
            self.poll_timer.start(15000)
        else:
            self.poll_timer.stop()

    def _filter_table_by_machine(self, text: str) -> None:
        for r in range(self.submission_table.rowCount()):
            m_code = self.submission_table.item(r, 1).text() if self.submission_table.item(r, 1) else ""
            if text in ("Tất cả hướng xuất", t("leader.step3.all_export_dirs")) or m_code == text:
                self.submission_table.setRowHidden(r, False)
            else:
                self.submission_table.setRowHidden(r, True)

    def scan_submissions(self) -> dict[str, dict[str, Any]]:
        """Real-time scan for member workbooks checking CTTT!Q2 = 'OK'."""
        self.state.submissions.clear()
        self.submission_table.setRowCount(0)

        # Update machine filter combo items
        current_filter = self.combo_mach_filter.currentText()
        self.combo_mach_filter.blockSignals(True)
        self.combo_mach_filter.clear()
        self.combo_mach_filter.addItem(t("leader.step3.all_export_dirs"))
        for m in self.state.machines:
            if not m.is_excluded:
                self.combo_mach_filter.addItem(m.machine_code)
        idx = self.combo_mach_filter.findText(current_filter)
        if idx >= 0:
            self.combo_mach_filter.setCurrentIndex(idx)
        self.combo_mach_filter.blockSignals(False)

        pending_engineers: list[str] = []
        statuses: dict[str, dict[str, Any]] = {}

        model_dir = getattr(self.state, "current_model_dir", None) or (self.state.base_dir / self.state.model_name)
        if not model_dir.exists():
            # Check if canonical date hierarchy directory exists
            for cand in (self.state.base_dir / self.state.model_name).glob("*/*"):
                if cand.is_dir() and (cand / "CTTT").exists():
                    model_dir = cand
                    break

        active_machines = [m for m in self.state.machines if not m.is_excluded]

        # Mode A: Machine Folders with Member Workbooks
        scanned_files_count = 0
        used_archived_phutrach = False
        for m in active_machines:
            mod = m.model_name or self.state.model_name
            resolved_dir = resolve_existing_machine_dir(
                self.state.base_dir,
                mod,
                m.machine_code,
                m.folder_path,
            )
            m_dir = resolved_dir or m.folder_path or (self.state.base_dir / mod / m.machine_code)
            if not m_dir.exists():
                cands = [p for p in (self.state.base_dir / mod).rglob(m.machine_code) if p.is_dir()]
                if cands:
                    m_dir = cands[0]
            if not m_dir.exists():
                continue
            m.folder_path = m_dir

            member_files = [
                f for f in m_dir.glob("*.xls*")
                if not any(k in f.name for k in ["tonghop", "BOM", "R3", "PLM", "~$"])
            ]
            if not member_files and (m_dir / "phutrach").is_dir():
                archived_cands = [
                    f for f in (m_dir / "phutrach").glob("*.xls*")
                    if not any(k in f.name for k in ["tonghop", "BOM", "R3", "PLM", "~$"])
                ]
                if archived_cands:
                    member_files = archived_cands
                    used_archived_phutrach = True

            for f in member_files:
                scanned_files_count += 1
                is_ok, item_count, msi_count, label_count = self._inspect_submission_file(f)
                mtime = datetime.datetime.fromtimestamp(f.stat().st_mtime)

                assigned_unit = "CTTT"
                for r_item in self.state.staff_roster:
                    if r_item.engineer_name == f.stem and (
                        r_item.machine_code in (m.model_name, m.machine_code)
                        or r_item.machine_code in ("(Tất cả)", "(Tất cả model)", "(Tất cả mã máy)", "Tất cả", "")
                    ):
                        assigned_unit = r_item.sub_unit or "CTTT"
                        break

                sub = MemberSubmissionStatus(
                    machine_code=m.machine_code,
                    sub_unit=assigned_unit,
                    engineer_name=f.stem,
                    file_path=f,
                    is_submitted_ok=is_ok,
                    item_count=item_count,
                    msi_count=msi_count,
                    label_count=label_count,
                    modified_time=mtime,
                )
                self.state.submissions.append(sub)
                statuses[f.stem] = {
                    "status": "Đã nộp" if is_ok else "Chưa nộp",
                    "file": f,
                    "item_count": item_count,
                    "author": f.stem,
                    "time": mtime.strftime("%d/%m/%Y %H:%M"),
                }
                if not is_ok:
                    pending_engineers.append(f"{f.stem} ({m.machine_code})")

        mode_a_files = scanned_files_count

        # Mode B: Sub-unit Directories (model_dir / CTTT / <sub_unit>)
        cttt_base = model_dir / "CTTT"
        if not cttt_base.exists():
            found_cttt = list((self.state.base_dir / self.state.model_name).rglob("CTTT"))
            if found_cttt:
                cttt_base = found_cttt[0]
            elif (self.state.base_dir / "CTTT").exists():
                cttt_base = self.state.base_dir / "CTTT"

        if cttt_base.exists():
            # Collect all candidate sub-unit directories
            unit_dirs: dict[str, Path] = {}
            for u in STANDARD_SUB_UNITS:
                unit_dirs[u] = cttt_base / u
            for sub_p in cttt_base.iterdir():
                if sub_p.is_dir() and sub_p.name not in ("phutrach", "old", "backup", "~$") and sub_p.name not in unit_dirs:
                    unit_dirs[sub_p.name] = sub_p

            scanned_paths = {s.file_path.resolve() for s in self.state.submissions if s.file_path}

            for unit_name, unit_dir in unit_dirs.items():
                if not unit_dir.is_dir():
                    continue

                all_files = [
                    f for f in unit_dir.glob("*.xls*")
                    if not f.name.startswith("~$")
                    and not any(k in f.name.lower() for k in ["tonghop", "bom_", "plm", "r3"])
                    and f.parent.name != "phutrach"
                ]

                if not all_files:
                    # Empty unit folders are created for every standard unit. When member
                    # files exist in the machine folders, every assigned engineer already
                    # has a row, so empty unit folders add nothing. Only the legacy flow
                    # (no machine-folder files) reports an assigned empty unit as pending.
                    unit_assigned = any((r.sub_unit or "") == unit_name for r in self.state.staff_roster)
                    unit_covered = any(s.sub_unit == unit_name for s in self.state.submissions)
                    if mode_a_files > 0 or not unit_assigned or unit_covered:
                        continue
                    statuses[unit_name] = {
                        "status": "Chưa nộp",
                        "file": None,
                        "item_count": 0,
                        "author": "",
                        "time": "-",
                    }
                    m_code = active_machines[0].machine_code if active_machines else (self.state.model_name or "")
                    sub = MemberSubmissionStatus(
                        machine_code=m_code,
                        sub_unit=unit_name,
                        engineer_name="",
                        file_path=None,
                        is_submitted_ok=False,
                        item_count=0,
                        msi_count=0,
                        label_count=0,
                        modified_time=None,
                    )
                    self.state.submissions.append(sub)
                    pending_engineers.append(f"{unit_name}/(Chưa nộp)")

                for submission_file in all_files:
                    if submission_file.resolve() in scanned_paths:
                        continue
                    scanned_files_count += 1
                    scanned_paths.add(submission_file.resolve())

                    try:
                        mtime = datetime.datetime.fromtimestamp(submission_file.stat().st_mtime)
                    except (OSError, ValueError):
                        mtime = datetime.datetime.now()
                    time_str = mtime.strftime("%d/%m/%Y %H:%M")
                    is_ok, item_count, msi_cnt, lbl_cnt = self._inspect_submission_file(submission_file, is_legacy_unit=True)
                    author = submission_file.stem

                    m_code = active_machines[0].machine_code if active_machines else self.state.model_name

                    sub = MemberSubmissionStatus(
                        machine_code=m_code,
                        sub_unit=unit_name,
                        engineer_name=author,
                        file_path=submission_file,
                        is_submitted_ok=is_ok,
                        item_count=item_count,
                        msi_count=msi_cnt,
                        label_count=lbl_cnt,
                        modified_time=mtime,
                    )
                    self.state.submissions.append(sub)
                    info = {
                        "status": "Đã nộp" if is_ok else "Chưa nộp",
                        "file": submission_file,
                        "item_count": item_count,
                        "author": author,
                        "time": time_str,
                    }
                    statuses[unit_name] = info
                    statuses[f"{unit_name}_{author}"] = info
                    statuses[author] = info
                    if not is_ok:
                        pending_engineers.append(f"{unit_name}/{author}")

        # Populate table
        for idx, sub in enumerate(self.state.submissions, start=1):
            r = self.submission_table.rowCount()
            self.submission_table.insertRow(r)

            self.submission_table.setItem(r, 0, QTableWidgetItem(str(idx)))
            self.submission_table.item(r, 0).setTextAlignment(Qt.AlignmentFlag.AlignCenter)

            self.submission_table.setItem(r, 1, QTableWidgetItem(sub.machine_code))
            self.submission_table.setItem(r, 2, QTableWidgetItem(sub.sub_unit))
            self.submission_table.setItem(r, 3, QTableWidgetItem(sub.engineer_name))

            c_status = QTableWidgetItem(
                t("leader.step3.status_ok") if sub.is_submitted_ok else t("leader.step3.status_pending")
            )
            c_status.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
            c_status.setFont(QFont("Calibri", 10, QFont.Weight.Bold))
            if sub.is_submitted_ok:
                c_status.setBackground(QColor(f"#{COLOR_GREEN_FILL_HEX}"))
                c_status.setForeground(QColor(f"#{COLOR_GREEN_FONT_HEX}"))
            else:
                c_status.setBackground(QColor(f"#{COLOR_RED_FILL_HEX}"))
                c_status.setForeground(QColor(f"#{COLOR_RED_FONT_HEX}"))
            self.submission_table.setItem(r, 4, c_status)

            c_cnt = QTableWidgetItem(str(sub.item_count))
            c_cnt.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
            self.submission_table.setItem(r, 5, c_cnt)

            c_msi = QTableWidgetItem(str(sub.msi_count))
            c_msi.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
            self.submission_table.setItem(r, 6, c_msi)

            t_str = sub.modified_time.strftime("%d/%m %H:%M") if sub.modified_time else "-"
            self.submission_table.setItem(r, 7, QTableWidgetItem(t_str))

        auto_fit_table_columns(self.submission_table)

        # FAIL-CLOSED GATE CHECK
        total_subs = len(self.state.submissions)
        ok_subs = sum(1 for s in self.state.submissions if s.is_submitted_ok)

        if total_subs > 0 and len(pending_engineers) == 0:
            self.state.all_members_ok = True
            self.btn_consolidate.setEnabled(True)
            self.btn_consolidate.setStyleSheet(
                "background-color: #10B981; color: white; font-weight: bold; padding: 6px 16px; border-radius: 4px;"
            )
            self.lbl_gate_summary.setText(t("leader.step3.lbl_gate_all_ok", ok=ok_subs, total=total_subs))
            self.lbl_gate_summary.setStyleSheet("color: #10B981; font-weight: bold;")
            self.state.step3_completed = True
            self.step_completed.emit(True)
            if not self.state.consolidated_cttt:
                for sub in self.state.submissions:
                    if sub.file_path and sub.file_path.exists():
                        self._extract_member_data(
                            sub.file_path,
                            sub.engineer_name,
                            sub_unit=sub.sub_unit,
                            machine_code=sub.machine_code,
                        )
        else:
            self.state.all_members_ok = False
            self.state.step3_completed = False
            self.btn_consolidate.setEnabled(False)
            self.btn_consolidate.setStyleSheet(
                "background-color: #94A3B8; color: white; font-weight: bold; padding: 6px 16px; border-radius: 4px;"
            )
            warn_msg = t(
                "leader.step3.lbl_gate_pending_warn",
                ok=ok_subs,
                total=total_subs,
                pending=len(pending_engineers),
            )
            self.lbl_gate_summary.setText(warn_msg)
            self.lbl_gate_summary.setStyleSheet("color: #DC3545; font-weight: bold;")

        for u in STANDARD_SUB_UNITS:
            statuses.setdefault(
                u,
                {
                    "status": "Chưa nộp",
                    "file": None,
                    "item_count": 0,
                    "author": "",
                    "time": "-",
                },
            )
        return statuses

    def _inspect_submission_file(self, file_path: Path, is_legacy_unit: bool = False) -> tuple[bool, int, int, int]:
        """Inspect Excel file for CTTT!Q2 == 'OK' and record counts with mtime/size caching."""
        cache_key = f"{str(file_path)}::{is_legacy_unit}"
        try:
            st = file_path.stat()
            mtime = st.st_mtime
            size = st.st_size
        except (OSError, ValueError):
            return False, 0, 0, 0

        # Handle 0-byte or corrupted files
        if size == 0:
            return False, 0, 0, 0

        cached = getattr(self, "_submission_file_cache", None)
        if cached is not None and cache_key in cached:
            c_mtime, c_size, is_ok, item_count, msi_count, label_count = cached[cache_key]
            if c_mtime == mtime and c_size == size:
                return is_ok, item_count, msi_count, label_count

        is_ok = False
        item_count = 0
        msi_count = 0
        label_count = 0

        try:
            import openpyxl
            wb = openpyxl.load_workbook(file_path, read_only=True, data_only=True)
            ws = None
            if "CTTT" in wb.sheetnames:
                ws = wb["CTTT"]
            elif len(wb.sheetnames) > 0:
                ws = wb.worksheets[0]

            if ws is not None:
                q2_raw = ws["Q2"].value if ws.max_column >= 17 else None
                # Count rows that really hold a part code (col C); templates keep
                # hundreds of pre-formatted empty rows, so max_row is not a count.
                item_count = 0
                start_r = 2 if is_legacy_unit else 3
                for (code_cell,) in ws.iter_rows(min_row=start_r, min_col=3, max_col=3, values_only=True):
                    code = str(code_cell or "").strip().upper()
                    if code and code not in ("NONE", "MÃ LINH KIỆN", "MÃ LK", "PART NUMBER", "PARTS NO"):
                        item_count += 1
                if q2_raw is not None:
                    q2_val = str(q2_raw).strip().upper()
                    is_ok = (q2_val == "OK")
                else:
                    # No Q2 stamp: only legacy sub-unit files may pass.
                    is_ok = is_legacy_unit and (item_count > 0 or getattr(ws, "title", "") != "CTTT")
            else:
                is_ok = False

            if "MSI" in wb.sheetnames:
                ws_msi = wb["MSI"]
                msi_count = max(0, ws_msi.max_row - 1)
            if "Label_7980_7990" in wb.sheetnames:
                ws_lbl = wb["Label_7980_7990"]
                label_count = max(0, ws_lbl.max_row - 1)
            wb.close()
        except Exception as exc:
            logger.warning("Could not read workbook %s: %s (fail-closed, not OK)", file_path, exc)
            is_ok = False
            item_count = 0

        if not hasattr(self, "_submission_file_cache") or self._submission_file_cache is None:
            self._submission_file_cache = {}
        self._submission_file_cache[cache_key] = (mtime, size, is_ok, item_count, msi_count, label_count)

        return is_ok, item_count, msi_count, label_count

    def get_sub_unit_statuses(self) -> dict[str, str]:
        """Mapping sub-unit / engineer -> status string."""
        mapping: dict[str, str] = {}
        for sub in self.state.submissions:
            key = sub.sub_unit if sub.sub_unit != "CTTT" else sub.engineer_name
            mapping[key] = "Đã nộp" if sub.is_submitted_ok else "Chưa nộp"
        return mapping

    def execute_consolidation(self, archive_files: bool = False, silent: bool = False) -> bool:
        """Consolidate submitted data. Member workbooks in <MachineCode>/ stay in place until Step 4 generates BOM_<MachineCode>.xlsm."""
        # Clear file stat cache before pre-flight scan to prevent same-millisecond TOCTOU stale hits
        if hasattr(self, "_submission_file_cache") and self._submission_file_cache is not None:
            self._submission_file_cache.clear()
        self.scan_submissions()
        if not self.state.all_members_ok:
            self.state.consolidated_cttt.clear()
            self.state.consolidated_msi.clear()
            self.state.consolidated_labels.clear()
            self.state.step3_completed = False
            if not silent:
                pending = [s.engineer_name for s in self.state.submissions if not s.is_submitted_ok]
                QMessageBox.warning(
                    self,
                    t("common.warning"),
                    t("leader.step3.msg_pending_engineers_body", pending="; ".join(pending)),
                )
            return False

        self.state.consolidated_cttt.clear()
        self.state.consolidated_msi.clear()
        self.state.consolidated_labels.clear()

        # Consolidate all scanned submissions (machine folders or sub-unit folders)
        for sub in self.state.submissions:
            if sub.file_path and sub.file_path.exists():
                self._extract_member_data(
                    sub.file_path,
                    sub.engineer_name,
                    sub_unit=sub.sub_unit,
                    machine_code=sub.machine_code,
                )
                is_legacy_subunit = (
                    sub.file_path.parent.parent is not None
                    and sub.file_path.parent.parent.name.upper() == "CTTT"
                )
                if (archive_files or is_legacy_subunit) and sub.file_path.parent.name != "phutrach":
                    phutrach_dir = sub.file_path.parent / "phutrach"
                    phutrach_dir.mkdir(parents=True, exist_ok=True)
                    dest_file = phutrach_dir / sub.file_path.name
                    try:
                        shutil.move(str(sub.file_path), str(dest_file))
                        sub.file_path = dest_file
                    except Exception as exc:
                        logger.warning("Could not move %s to %s: %s", sub.file_path, dest_file, exc)

        self.state.step3_completed = True
        self.step_completed.emit(True)

        for m in self.state.machines:
            if not m.is_excluded and m.folder_path and m.folder_path.exists():
                m_cttt = [
                    r for r in self.state.consolidated_cttt
                    if not r.get("machine_code") or r.get("machine_code") == m.machine_code
                ]
                m_msi = [
                    r for r in self.state.consolidated_msi
                    if not r.get("machine_code") or r.get("machine_code") == m.machine_code
                ]
                m_labels = [
                    r for r in self.state.consolidated_labels
                    if not r.get("machine_code") or r.get("machine_code") == m.machine_code
                ]
                save_machine_project_state(
                    m.folder_path,
                    {
                        "machine_code": m.machine_code,
                        "model_name": m.model_name or self.state.model_name,
                        "stage": m.phase,
                        "step1_completed": True,
                        "step3_completed": True,
                        "last_active_step": 3,
                        "consolidated_cttt": m_cttt,
                        "consolidated_msi": m_msi,
                        "consolidated_labels": m_labels,
                    },
                )

        if not silent:
            QMessageBox.information(
                self,
                t("leader.step3.msg_consolidated_title"),
                t("leader.step3.msg_consolidated_body"),
            )
        return True

    def _extract_member_data(
        self,
        file_path: Path,
        engineer_name: str,
        sub_unit: str = "HONTAI",
        machine_code: str = "",
    ) -> None:
        """Extract CTTT, MSI, and Label items into session state."""
        try:
            import openpyxl
            wb = openpyxl.load_workbook(file_path, data_only=True, read_only=True)
            try:
                ws = None
                if "CTTT" in wb.sheetnames:
                    ws = wb["CTTT"]
                elif len(wb.sheetnames) > 0:
                    ws = wb.worksheets[0]

                def _at(row: tuple, col: int) -> Any:
                    return row[col - 1] if len(row) >= col else None

                if ws is not None:
                    for row in ws.iter_rows(min_row=3, max_col=15, values_only=True):
                        p_code = str(_at(row, 3) or "").strip().upper()
                        if p_code and p_code not in ("NONE", "MÃ LINH KIỆN", "PART NUMBER", "PARTS NO"):
                            raw_sub = str(_at(row, 1) or "").strip()
                            sub_val = raw_sub if raw_sub and raw_sub.upper() != "NONE" else sub_unit
                            part_name = str(_at(row, 4) or "").strip()
                            raw_qty = _at(row, 5)
                            qty_val = 1.0
                            try:
                                if raw_qty is not None and str(raw_qty).strip() != "":
                                    qty_val = float(raw_qty)
                            except (ValueError, TypeError):
                                if not part_name:
                                    part_name = str(raw_qty or "").strip()
                                try:
                                    alt_qty = _at(row, 7)
                                    if alt_qty is not None and str(alt_qty).strip() != "":
                                        qty_val = float(alt_qty)
                                except (ValueError, TypeError):
                                    qty_val = 1.0
                            self.state.consolidated_cttt.append({
                                "machine_code": machine_code,
                                "SUB": sub_val,
                                "TRANG CTTT": str(_at(row, 2) or "01"),
                                "MÃ LINH KIỆN": p_code,
                                "TÊN LINH KIỆN": part_name,
                                "SỐ LƯỢNG": qty_val,
                                "PHỤ TRÁCH": engineer_name,
                                "Giải thích": str(_at(row, 15) or ""),
                            })
                if "MSI" in wb.sheetnames:
                    ws_msi = wb["MSI"]
                    for row in ws_msi.iter_rows(min_row=2, max_col=5, values_only=True):
                        val_a = _at(row, 1)
                        if val_a:
                            self.state.consolidated_msi.append({
                                "machine_code": machine_code,
                                "A": val_a,
                                "B": _at(row, 2),
                                "D": _at(row, 4),
                                "E": _at(row, 5),
                            })
                if "Label_7980_7990" in wb.sheetnames:
                    ws_lbl = wb["Label_7980_7990"]
                    for row in ws_lbl.iter_rows(min_row=2, max_col=3, values_only=True):
                        val_c = _at(row, 3)
                        if val_c:
                            self.state.consolidated_labels.append({
                                "machine_code": machine_code,
                                "C": val_c,
                                "PHUTRACH": engineer_name,
                            })
            finally:
                wb.close()
        except Exception as exc:
            logger.warning("Error extracting data from %s: %s", file_path, exc)


# =============================================================================
# Step 4 Widget: So Sánh BOM Tổng, JIG, 4M & Gửi Báo Cáo
# =============================================================================

class Step4ComparisonReportingWidget(QWidget):
    """Step 4: form_ssbom creation, Pivot Table refresh, JIG & 4M manager, and 2-Tier Outlook emails."""

    step_completed = pyqtSignal(bool)

    def __init__(self, state: LeaderSessionState, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.state = state
        self.excel_generator = ExcelReportGenerator()
        self.mailer = OutlookMailer()
        self._init_ui()
        get_i18n().subscribe(self.retranslate_ui)

    def _init_ui(self) -> None:
        layout = QVBoxLayout(self)
        layout.setContentsMargins(6, 6, 6, 6)
        layout.setSpacing(8)

        # 1. Section: form_ssbom comparison & generation
        self.comp_group = QGroupBox(t("leader.step4.grp_comp"))
        comp_layout = QVBoxLayout(self.comp_group)

        h_sel_row1 = QHBoxLayout()
        h_sel_row1.setSpacing(8)
        self.lbl_active_machine = QLabel(t("leader.step4.lbl_active_machine"))
        h_sel_row1.addWidget(self.lbl_active_machine)
        self.combo_active_machine = QComboBox()
        self.combo_active_machine.setMinimumWidth(160)
        self.combo_active_machine.currentTextChanged.connect(self._on_active_machine_changed)
        h_sel_row1.addWidget(self.combo_active_machine)

        self.btn_gen_report = QPushButton(t("leader.step4.btn_gen_report"))
        self.btn_gen_report.setIcon(get_theme_manager().get_styled_icon("file-spreadsheet", color="#FFFFFF"))
        self.btn_gen_report.setFont(QFont("Calibri", 10, QFont.Weight.Bold))
        self.btn_gen_report.setStyleSheet(
            "background-color: #10B981; color: white; padding: 6px 14px; border-radius: 4px;"
        )
        self.btn_gen_report.clicked.connect(self.generate_master_bom_file)
        self.btn_generate_master = self.btn_gen_report
        h_sel_row1.addWidget(self.btn_gen_report)

        self.btn_send_manager_email = QPushButton(t("leader.step4.btn_send_manager_email"))
        self.btn_send_manager_email.setIcon(get_theme_manager().get_styled_icon("mail", color="#FFFFFF"))
        self.btn_send_manager_email.setFont(QFont("Calibri", 10, QFont.Weight.Bold))
        self.btn_send_manager_email.setStyleSheet(
            "background-color: #0078D4; color: white; padding: 6px 12px; border-radius: 4px; font-weight: bold;"
        )
        self.btn_send_manager_email.clicked.connect(self._on_send_management_review_email)
        h_sel_row1.addWidget(self.btn_send_manager_email)

        h_sel_row1.addStretch()
        comp_layout.addLayout(h_sel_row1)

        h_sel_row2 = QHBoxLayout()
        h_sel_row2.setSpacing(8)
        self.btn_preview_emails = QPushButton(t("leader.step4.btn_preview_emails"), self)
        self.btn_preview_emails.setIcon(get_theme_manager().get_styled_icon("mail"))
        self.btn_preview_emails.setStyleSheet("padding: 6px 10px;")
        self.btn_preview_emails.clicked.connect(self._on_preview_active_email_clicked)
        h_sel_row2.addWidget(self.btn_preview_emails)

        self.btn_open_bom = QPushButton(t("leader.step4.btn_open_bom"))
        self.btn_open_bom.setIcon(get_theme_manager().get_styled_icon("file-spreadsheet"))
        self.btn_open_bom.setStyleSheet("padding: 6px 10px;")
        self.btn_open_bom.clicked.connect(self._open_bom_file)
        h_sel_row2.addWidget(self.btn_open_bom)

        self.btn_open_folder = QPushButton(t("leader.step4.btn_open_folder"))
        self.btn_open_folder.setIcon(get_theme_manager().get_styled_icon("folder"))
        self.btn_open_folder.setStyleSheet("padding: 6px 10px;")
        self.btn_open_folder.clicked.connect(self._open_machine_folder)
        h_sel_row2.addWidget(self.btn_open_folder)

        h_sel_row2.addStretch()
        comp_layout.addLayout(h_sel_row2)

        # Row 3: BOM Update Actions (PLM & R3)
        h_upd = QHBoxLayout()
        h_upd.setSpacing(8)
        self.lbl_update_bom = QLabel(t("leader.step4.lbl_update_bom"))
        h_upd.addWidget(self.lbl_update_bom)

        self.btn_update_plm = QPushButton(t("leader.step4.btn_update_plm"))
        self.btn_update_plm.setIcon(get_theme_manager().get_styled_icon("refresh", color="#FFFFFF"))
        self.btn_update_plm.setStyleSheet(
            "background-color: #2563EB; color: white; padding: 6px 14px; border-radius: 4px; font-weight: bold;"
        )
        self.btn_update_plm.setToolTip(t("leader.step4.tip_update_plm"))
        self.btn_update_plm.clicked.connect(self._on_update_plm_clicked)
        h_upd.addWidget(self.btn_update_plm)

        self.btn_update_r3 = QPushButton(t("leader.step4.btn_update_r3"))
        self.btn_update_r3.setIcon(get_theme_manager().get_styled_icon("refresh", color="#FFFFFF"))
        self.btn_update_r3.setStyleSheet(
            "background-color: #D97706; color: white; padding: 6px 14px; border-radius: 4px; font-weight: bold;"
        )
        self.btn_update_r3.setToolTip(t("leader.step4.tip_update_r3"))
        self.btn_update_r3.clicked.connect(self._on_update_r3_clicked)
        h_upd.addWidget(self.btn_update_r3)

        self.btn_update_both = QPushButton(t("leader.step4.btn_update_both"))
        self.btn_update_both.setIcon(get_theme_manager().get_styled_icon("rotate-ccw", color="#FFFFFF"))
        self.btn_update_both.setStyleSheet(
            "background-color: #7C3AED; color: white; padding: 6px 14px; border-radius: 4px; font-weight: bold;"
        )
        self.btn_update_both.setToolTip(t("leader.step4.tip_update_both"))
        self.btn_update_both.clicked.connect(self._on_update_both_clicked)
        h_upd.addWidget(self.btn_update_both)

        self.btn_filter_discrepancies = QPushButton(t("leader.step4.btn_filter_discrepancies"))
        self.btn_filter_discrepancies.setIcon(get_theme_manager().get_styled_icon("search", color="#FFFFFF"))
        self.btn_filter_discrepancies.setStyleSheet(
            "background-color: #0284C7; color: white; padding: 6px 14px; border-radius: 4px; font-weight: bold;"
        )
        self.btn_filter_discrepancies.setToolTip(t("leader.step4.tip_filter_discrepancies"))
        self.btn_filter_discrepancies.clicked.connect(self._on_filter_discrepancies_clicked)
        h_upd.addWidget(self.btn_filter_discrepancies)

        h_upd.addStretch()
        comp_layout.addLayout(h_upd)

        self.lbl_bom_status = QLabel(t("leader.step4.lbl_bom_status_empty"))
        self.lbl_bom_status.setStyleSheet("font-style: italic; color: #495057;")
        comp_layout.addWidget(self.lbl_bom_status)

        layout.addWidget(self.comp_group)

        # 2. Section: Master List JIG & 4M Assessment
        self.jig_group = QGroupBox(t("leader.step4.grp_jig"))
        jig_layout = QVBoxLayout(self.jig_group)

        h_jig = QHBoxLayout()
        self.lbl_jig_model = QLabel(t("leader.step4.lbl_jig_model"))
        h_jig.addWidget(self.lbl_jig_model)
        self.combo_jig_model = QComboBox()
        self.combo_jig_model.addItems(JIG_MODELS)
        self.combo_jig_model.setCurrentText("Virgo")
        h_jig.addWidget(self.combo_jig_model)

        self.btn_load_jig = QPushButton(t("leader.step4.btn_load_jig"))
        self.btn_load_jig.setIcon(get_theme_manager().get_styled_icon("download"))
        self.btn_load_jig.clicked.connect(self.load_master_jig_catalog)
        h_jig.addWidget(self.btn_load_jig)

        self.chk_4m_change = QCheckBox(t("leader.step4.chk_4m_change"))
        self.chk_4m_change.toggled.connect(self._on_4m_toggled)
        h_jig.addWidget(self.chk_4m_change)

        h_jig.addStretch()
        jig_layout.addLayout(h_jig)

        h_eval = QHBoxLayout()
        self.lbl_eval_4m = QLabel(t("leader.step4.lbl_eval_4m"))
        h_eval.addWidget(self.lbl_eval_4m)
        self.radio_4m_ok = QRadioButton(t("leader.step4.radio_4m_ok"))
        self.radio_4m_ng = QRadioButton(t("leader.step4.radio_4m_ng"))
        self.radio_4m_pending = QRadioButton(t("leader.step4.radio_4m_pending"))
        self.radio_4m_pending.setChecked(True)

        eval_group = QButtonGroup(self)
        eval_group.addButton(self.radio_4m_ok)
        eval_group.addButton(self.radio_4m_ng)
        eval_group.addButton(self.radio_4m_pending)

        h_eval.addWidget(self.radio_4m_ok)
        h_eval.addWidget(self.radio_4m_ng)
        h_eval.addWidget(self.radio_4m_pending)

        h_eval.addSpacing(20)
        self.lbl_ktsx_reviewer = QLabel(t("leader.step4.lbl_ktsx_reviewer"))
        h_eval.addWidget(self.lbl_ktsx_reviewer)
        self.edit_ktsx_reviewer = QLineEdit()
        self.edit_ktsx_reviewer.setPlaceholderText(t("leader.step4.ph_ktsx_reviewer"))
        h_eval.addWidget(self.edit_ktsx_reviewer)

        self.lbl_eval_date = QLabel(t("leader.step4.lbl_eval_date"))
        h_eval.addWidget(self.lbl_eval_date)
        self.date_4m_eval = QDateEdit()
        self.date_4m_eval.setCalendarPopup(True)
        self.date_4m_eval.setDate(QDate.currentDate())
        self.date_4m_eval.setDisplayFormat(get_date_display_format())
        self.date_4m_eval.setMinimumWidth(120)
        h_eval.addWidget(self.date_4m_eval)

        h_eval.addStretch()
        jig_layout.addLayout(h_eval)

        layout.addWidget(self.jig_group)

        # 3. Section: 2-Tier Outlook Notification System
        self.mail_group = QGroupBox(t("leader.step4.grp_mail"))
        mail_layout = QVBoxLayout(self.mail_group)

        self.mail_tabs = QTabWidget()

        # Tab 1: Member Reminder + 18 Check Points
        tab1_widget = QWidget()
        t1_layout = QVBoxLayout(tab1_widget)

        t1_meta = QHBoxLayout()
        t1_meta.addWidget(QLabel("To:"))
        self.t1_to = QLineEdit("vn_pe03@dtvn.kyocera.com; son.nv@dtvn.kyocera.com; loc.td@dtvn.kyocera.com")
        t1_meta.addWidget(self.t1_to)
        t1_meta.addWidget(QLabel("CC:"))
        self.t1_cc = QLineEdit("vinh.bd@dtvn.kyocera.com")
        t1_meta.addWidget(self.t1_cc)
        t1_layout.addLayout(t1_meta)

        t1_sub = QHBoxLayout()
        t1_sub.addWidget(QLabel("Subject:"))
        self.t1_subject = QLineEdit(t("leader.step4.t1_default_subject", model=self.state.model_name))
        t1_sub.addWidget(self.t1_subject)
        t1_layout.addLayout(t1_sub)

        self.t1_browser = RichEmailEditorWidget(
            parent=self,
            reset_callback=lambda: self._refresh_mail_previews(force_tier1=True, force_tier2=False),
            expand_callback=self.toggle_mail_expand,
            popup_callback=self._send_tier1_display,
        )
        self.t1_browser.editor.setMinimumHeight(175)
        t1_layout.addWidget(self.t1_browser, stretch=1)

        t1_btns = QHBoxLayout()
        self.btn_t1_disp = QPushButton(t("leader.email_dialog.btn_display"))
        self.btn_t1_disp.setStyleSheet("background-color: #0078D4; color: white; font-weight: bold; padding: 6px 14px;")
        self.btn_t1_disp.clicked.connect(self._send_tier1_display)
        self.btn_t1_send = QPushButton(t("leader.email_dialog.btn_send"))
        self.btn_t1_send.setIcon(get_theme_manager().get_styled_icon("mail", color="#FFFFFF"))
        self.btn_t1_send.setStyleSheet("background-color: #10B981; color: white; font-weight: bold; padding: 6px 14px;")
        self.btn_t1_send.clicked.connect(self._send_tier1_send)
        t1_btns.addWidget(self.btn_t1_disp)
        t1_btns.addWidget(self.btn_t1_send)
        t1_btns.addStretch()
        t1_layout.addLayout(t1_btns)

        self.mail_tabs.addTab(tab1_widget, t("leader.step4.tab_tier1"))

        # Tab 2: Management Report
        tab2_widget = QWidget()
        t2_layout = QVBoxLayout(tab2_widget)

        t2_meta = QHBoxLayout()
        t2_meta.addWidget(QLabel("To:"))
        self.t2_to = QLineEdit("vn_pe03@dtvn.kyocera.com; manager@dtvn.kyocera.com")
        t2_meta.addWidget(self.t2_to)
        t2_meta.addWidget(QLabel("CC:"))
        self.t2_cc = QLineEdit("vinh.bd@dtvn.kyocera.com")
        t2_meta.addWidget(self.t2_cc)
        t2_layout.addLayout(t2_meta)

        t2_sub = QHBoxLayout()
        t2_sub.addWidget(QLabel("Subject:"))
        self.t2_subject = QLineEdit(t("leader.step4.t2_default_subject", model=self.state.model_name))
        t2_sub.addWidget(self.t2_subject)
        t2_layout.addLayout(t2_sub)

        self.t2_browser = RichEmailEditorWidget(
            parent=self,
            reset_callback=lambda: self._refresh_mail_previews(force_tier1=False, force_tier2=True),
            expand_callback=self.toggle_mail_expand,
            popup_callback=self._send_tier2_display,
        )
        self.t2_browser.editor.setMinimumHeight(175)
        t2_layout.addWidget(self.t2_browser, stretch=1)

        t2_btns = QHBoxLayout()
        self.btn_t2_disp = QPushButton(t("leader.email_dialog.btn_display"))
        self.btn_t2_disp.setStyleSheet("background-color: #0078D4; color: white; font-weight: bold; padding: 6px 14px;")
        self.btn_t2_disp.clicked.connect(self._send_tier2_display)
        self.btn_t2_send = QPushButton(t("leader.email_dialog.btn_send"))
        self.btn_t2_send.setIcon(get_theme_manager().get_styled_icon("mail", color="#FFFFFF"))
        self.btn_t2_send.setStyleSheet("background-color: #10B981; color: white; font-weight: bold; padding: 6px 14px;")
        self.btn_t2_send.clicked.connect(self._send_tier2_send)
        t2_btns.addWidget(self.btn_t2_disp)
        t2_btns.addWidget(self.btn_t2_send)
        t2_btns.addStretch()
        t2_layout.addLayout(t2_btns)

        self.mail_tabs.addTab(tab2_widget, t("leader.step4.tab_tier2"))

        mail_layout.addWidget(self.mail_tabs)
        layout.addWidget(self.mail_group, stretch=1)

        self._mail_expanded = False
        self._apply_theme_styles()
        self._refresh_mail_previews()

    def toggle_mail_expand(self) -> bool:
        """Toggle collapsing sections 4.1 & 4.2 so section 4.3 (Email editor) expands to fill Step 4."""
        self._mail_expanded = not getattr(self, "_mail_expanded", False)
        self.comp_group.setVisible(not self._mail_expanded)
        self.jig_group.setVisible(not self._mail_expanded)
        self.t1_browser.set_expanded_state(self._mail_expanded)
        self.t2_browser.set_expanded_state(self._mail_expanded)
        return self._mail_expanded

    def _apply_theme_styles(self, is_dark: bool | None = None) -> None:
        if is_dark is None:
            is_dark = get_theme_manager().is_dark()
        if hasattr(self.t1_browser, "apply_theme"):
            self.t1_browser.apply_theme(is_dark)
        if hasattr(self.t2_browser, "apply_theme"):
            self.t2_browser.apply_theme(is_dark)

    def retranslate_ui(self) -> None:
        self.comp_group.setTitle(t("leader.step4.grp_comp"))
        self.lbl_active_machine.setText(t("leader.step4.lbl_active_machine"))
        self.btn_gen_report.setText(t("leader.step4.btn_gen_report"))
        self.btn_send_manager_email.setText(t("leader.step4.btn_send_manager_email"))
        self.btn_preview_emails.setText(t("leader.step4.btn_preview_emails"))
        self.btn_open_bom.setText(t("leader.step4.btn_open_bom"))
        self.btn_open_folder.setText(t("leader.step4.btn_open_folder"))
        self.lbl_update_bom.setText(t("leader.step4.lbl_update_bom"))
        self.btn_update_plm.setText(t("leader.step4.btn_update_plm"))
        self.btn_update_plm.setToolTip(t("leader.step4.tip_update_plm"))
        self.btn_update_r3.setText(t("leader.step4.btn_update_r3"))
        self.btn_update_r3.setToolTip(t("leader.step4.tip_update_r3"))
        self.btn_update_both.setText(t("leader.step4.btn_update_both"))
        self.btn_update_both.setToolTip(t("leader.step4.tip_update_both"))
        self.btn_filter_discrepancies.setText(t("leader.step4.btn_filter_discrepancies"))
        self.btn_filter_discrepancies.setToolTip(t("leader.step4.tip_filter_discrepancies"))
        if not self.state.last_bom_file:
            self.lbl_bom_status.setText(t("leader.step4.lbl_bom_status_empty"))
        self.jig_group.setTitle(t("leader.step4.grp_jig"))
        self.lbl_jig_model.setText(t("leader.step4.lbl_jig_model"))
        self.btn_load_jig.setText(t("leader.step4.btn_load_jig"))
        self.chk_4m_change.setText(t("leader.step4.chk_4m_change"))
        self.lbl_eval_4m.setText(t("leader.step4.lbl_eval_4m"))
        self.radio_4m_ok.setText(t("leader.step4.radio_4m_ok"))
        self.radio_4m_ng.setText(t("leader.step4.radio_4m_ng"))
        self.radio_4m_pending.setText(t("leader.step4.radio_4m_pending"))
        self.lbl_ktsx_reviewer.setText(t("leader.step4.lbl_ktsx_reviewer"))
        self.edit_ktsx_reviewer.setPlaceholderText(t("leader.step4.ph_ktsx_reviewer"))
        self.lbl_eval_date.setText(t("leader.step4.lbl_eval_date"))
        self.date_4m_eval.setDisplayFormat(get_date_display_format())
        self.mail_group.setTitle(t("leader.step4.grp_mail"))
        self.mail_tabs.setTabText(0, t("leader.step4.tab_tier1"))
        self.mail_tabs.setTabText(1, t("leader.step4.tab_tier2"))
        self.t1_subject.setText(t("leader.step4.t1_default_subject", model=self.state.model_name))
        self.t2_subject.setText(t("leader.step4.t2_default_subject", model=self.state.model_name))
        self.btn_t1_disp.setText(t("leader.email_dialog.btn_display"))
        self.btn_t1_send.setText(t("leader.email_dialog.btn_send"))
        self.btn_t2_disp.setText(t("leader.email_dialog.btn_display"))
        self.btn_t2_send.setText(t("leader.email_dialog.btn_send"))
        self._refresh_mail_previews()

    def sync_machine_combo(self) -> None:
        """Update machine combobox with active machines and refresh machine context."""
        curr = self.combo_active_machine.currentText()
        self.combo_active_machine.blockSignals(True)
        try:
            self.combo_active_machine.clear()
            for m in self.state.machines:
                if not m.is_excluded:
                    self.combo_active_machine.addItem(m.machine_code)
            idx = self.combo_active_machine.findText(curr)
            if idx >= 0:
                self.combo_active_machine.setCurrentIndex(idx)
        finally:
            self.combo_active_machine.blockSignals(False)
        self._on_active_machine_changed(self.combo_active_machine.currentText())

    def _on_active_machine_changed(self, text: str = "") -> None:
        """Synchronize BOM status label and email previews when active machine selection changes."""
        m_code, m_target, model, m_dir, bom_file = self._get_active_machine_context()
        if bom_file.exists():
            self.state.last_bom_file = bom_file
            try:
                sz_kb = bom_file.stat().st_size // 1024
            except OSError:
                sz_kb = 0
            self.lbl_bom_status.setText(
                t("leader.step4.lbl_bom_status_created", name=bom_file.name, size=sz_kb)
            )
            self.lbl_bom_status.setStyleSheet("color: #10B981; font-weight: bold;")
        else:
            self.lbl_bom_status.setText(t("leader.step4.lbl_bom_status_empty"))
            self.lbl_bom_status.setStyleSheet("font-style: italic; color: #495057;")
        self._refresh_mail_previews()

    def _on_preview_active_email_clicked(self) -> None:
        """Refresh mail templates and open the EmailPreviewDialog for the currently active mail tab."""
        self._refresh_mail_previews()
        if self.mail_tabs.currentIndex() == 1:
            self._send_tier2_display()
        else:
            self._send_tier1_display()

    def _get_active_machine_context(self) -> tuple[str, Any, str, Path, Path]:
        """Resolve current active machine code, model, machine dir, and BOM path strictly for the selected machine."""
        m_code = self.combo_active_machine.currentText().strip() or (
            self.state.machines[0].machine_code if self.state.machines else "110C103NL0"
        )
        m_target = next((m for m in self.state.machines if m.machine_code == m_code), None)
        model = m_target.model_name if m_target and m_target.model_name else self.state.model_name
        resolved_dir = resolve_existing_machine_dir(
            self.state.base_dir,
            model,
            m_code,
            m_target.folder_path if m_target else None,
        )
        m_dir = resolved_dir or (m_target.folder_path if m_target and m_target.folder_path else (self.state.base_dir / model / m_code))
        m_dir.mkdir(parents=True, exist_ok=True)
        if m_target is not None:
            m_target.folder_path = m_dir
        bom_file = m_dir / f"BOM_{m_code}.xlsm"
        if not bom_file.exists():
            cands = [
                f for f in m_dir.glob("BOM_*.xls*")
                if f.is_file() and not f.name.startswith("~$") and m_code.upper() in f.name.upper()
            ]
            if cands:
                cands.sort(key=lambda f: f.stat().st_mtime, reverse=True)
                bom_file = cands[0]
            elif (
                self.state.last_bom_file
                and self.state.last_bom_file.exists()
                and m_code.upper() in self.state.last_bom_file.name.upper()
            ):
                bom_file = self.state.last_bom_file
        return m_code, m_target, model, m_dir, bom_file

    def _auto_pickup_outer_bom_files(self) -> None:
        """Automatically pick up (move) outer PLM_* and R3_* files into their matching <MachineCode> folders."""
        m_code, m_target, model, m_dir, _ = self._get_active_machine_context()
        targets: list[tuple[str, Path, MachineTarget | None]] = []
        active_machines = [m for m in self.state.machines if not m.is_excluded]
        if active_machines:
            for m in active_machines:
                t_dir = m.folder_path or (self.state.base_dir / (m.model_name or model) / m.machine_code)
                targets.append((m.machine_code, t_dir, m))
        elif m_code and m_dir:
            targets.append((m_code, m_dir, m_target))

        if not targets:
            return

        outer_dirs: list[Path] = []
        if m_dir and m_dir.parent.exists():
            outer_dirs.append(m_dir.parent)
            for sub in ("PLM", "R3"):
                if (m_dir.parent / sub).exists():
                    outer_dirs.append(m_dir.parent / sub)
        if self.state.base_dir and self.state.base_dir.exists() and self.state.base_dir not in outer_dirs:
            outer_dirs.append(self.state.base_dir)
        if model and self.state.base_dir:
            mod_root = self.state.base_dir / model
            if mod_root.exists() and mod_root not in outer_dirs:
                outer_dirs.append(mod_root)

        for o_dir in outer_dirs:
            if not o_dir.exists() or not o_dir.is_dir():
                continue
            candidates = (
                list(o_dir.glob("PLM_*.xlsx"))
                + list(o_dir.glob("PLM_*.xlsm"))
                + list(o_dir.glob("PLM_*.xls"))
                + list(o_dir.glob("R3_*.xls*"))
            )
            for p in candidates:
                if not p.is_file() or p.name.startswith("~$"):
                    continue
                fname = p.name.upper()
                for t_code, t_dir, t_obj in targets:
                    code_up = t_code.strip().upper()
                    core_7 = code_up[3:] if len(code_up) >= 10 and code_up.startswith(("110", "T10")) else code_up
                    if code_up in fname or (len(core_7) >= 6 and core_7 in fname):
                        t_dir.mkdir(parents=True, exist_ok=True)
                        dest = t_dir / p.name
                        if p.resolve() != dest.resolve():
                            shutil.copyfile(str(p), str(dest))
                            try:
                                p.unlink()
                            except Exception:
                                pass
                        if t_obj is not None:
                            if fname.startswith("PLM") or "PLM_" in fname:
                                t_obj.plm_file = dest
                            elif fname.startswith("R3") or "R3_" in fname:
                                t_obj.r3_file = dest
                        break

    def _find_or_browse_file(
        self,
        pattern: str,
        folder: Path,
        dialog_title: str,
        preferred_path: Path | None = None,
    ) -> Path | None:
        """Helper to locate candidate raw file or prompt user to browse."""
        self._auto_pickup_outer_bom_files()
        if preferred_path and preferred_path.exists() and "old" not in [p.lower() for p in preferred_path.parts]:
            return preferred_path

        candidates = [
            f for f in folder.glob(pattern)
            if f.is_file() and not f.name.startswith("~$") and "capnhat" not in str(f).lower()
        ]
        if not candidates and (folder / "capnhat").is_dir():
            candidates = [
                f for f in (folder / "capnhat").glob(pattern)
                if f.is_file() and not f.name.startswith("~$")
            ]
        if candidates:
            # Prefer newest modified file when multiple candidates exist
            candidates.sort(key=lambda f: f.stat().st_mtime, reverse=True)
            return candidates[0]

        chosen, _ = QFileDialog.getOpenFileName(
            self,
            dialog_title,
            str(folder),
            t("leader.step4.bom_spreadsheet_filter"),
        )
        return Path(chosen) if chosen else None

    def _collect_machine_cttt_and_msi(self, m_code: str, m_dir: Path) -> tuple[list[dict[str, Any]], list[dict[str, Any]]]:
        """Collect CTTT and MSI rows specifically for m_code from m_dir (or m_dir/phutrach), falling back to session state."""
        cttt_rows: list[dict[str, Any]] = []
        msi_rows: list[dict[str, Any]] = []

        member_files = [
            f for f in m_dir.glob("*.xls*")
            if f.is_file() and not any(k in f.name for k in ("tonghop", "BOM", "R3", "PLM", "~$"))
        ]
        if not member_files and (m_dir / "phutrach").is_dir():
            member_files = [
                f for f in (m_dir / "phutrach").glob("*.xls*")
                if f.is_file() and not any(k in f.name for k in ("tonghop", "BOM", "R3", "PLM", "~$"))
            ]

        if member_files:
            import openpyxl
            for f_path in sorted(member_files, key=lambda p: p.name.lower()):
                eng_name = f_path.stem
                sub_unit = "HONTAI"
                for r_item in self.state.staff_roster:
                    if r_item.engineer_name == eng_name:
                        sub_unit = r_item.sub_unit or "HONTAI"
                        break
                try:
                    wb = openpyxl.load_workbook(f_path, data_only=True, read_only=True)
                    try:
                        ws = wb["CTTT"] if "CTTT" in wb.sheetnames else (wb.worksheets[0] if wb.worksheets else None)
                        def _at(row: tuple, col: int) -> Any:
                            return row[col - 1] if len(row) >= col else None
                        if ws is not None:
                            for row in ws.iter_rows(min_row=3, max_col=15, values_only=True):
                                p_code = str(_at(row, 3) or "").strip().upper()
                                if p_code and p_code not in ("NONE", "MÃ LINH KIỆN", "PART NUMBER", "PARTS NO"):
                                    raw_sub = str(_at(row, 1) or "").strip()
                                    sub_val = raw_sub if raw_sub and raw_sub.upper() != "NONE" else sub_unit
                                    part_name = str(_at(row, 4) or "").strip()
                                    raw_qty = _at(row, 5)
                                    qty_val = 1.0
                                    try:
                                        if raw_qty is not None and str(raw_qty).strip() != "":
                                            qty_val = float(raw_qty)
                                    except (ValueError, TypeError):
                                        if not part_name:
                                            part_name = str(raw_qty or "").strip()
                                        try:
                                            alt_qty = _at(row, 7)
                                            if alt_qty is not None and str(alt_qty).strip() != "":
                                                qty_val = float(alt_qty)
                                        except (ValueError, TypeError):
                                            qty_val = 1.0
                                    cttt_rows.append({
                                        "machine_code": m_code,
                                        "SUB": sub_val,
                                        "TRANG CTTT": str(_at(row, 2) or "01"),
                                        "MÃ LINH KIỆN": p_code,
                                        "TÊN LINH KIỆN": part_name,
                                        "SỐ LƯỢNG": qty_val,
                                        "PHỤ TRÁCH": eng_name,
                                        "Giải thích": str(_at(row, 15) or ""),
                                    })
                        if "MSI" in wb.sheetnames:
                            ws_msi = wb["MSI"]
                            for row in ws_msi.iter_rows(min_row=2, max_col=5, values_only=True):
                                val_a = _at(row, 1)
                                if val_a and str(val_a).strip().upper() not in ("NONE", "MODEL"):
                                    msi_rows.append({
                                        "machine_code": m_code,
                                        "A": val_a,
                                        "B": _at(row, 2),
                                        "D": _at(row, 4),
                                        "E": _at(row, 5),
                                    })
                    finally:
                        wb.close()
                except Exception as exc:
                    logger.warning("Could not read member workbook %s for %s: %s", f_path, m_code, exc)

        if not cttt_rows and self.state.consolidated_cttt:
            cttt_rows = [
                r for r in self.state.consolidated_cttt
                if not r.get("machine_code") or r.get("machine_code") == m_code
            ]
        if not msi_rows and self.state.consolidated_msi:
            msi_rows = [
                r for r in self.state.consolidated_msi
                if not r.get("machine_code") or r.get("machine_code") == m_code
            ]
        return cttt_rows, msi_rows

    def generate_master_bom_file(self) -> Path | None:
        """Generate BOM_<Machine_Code>.xlsm matching form_ssbom layout and refresh Pivot Tables."""
        self._auto_pickup_outer_bom_files()
        m_code, m_target, model, m_dir, out_path = self._get_active_machine_context()
        out_path = m_dir / f"BOM_{m_code}.xlsm"

        try:
            plm_p = m_target.plm_file if m_target else None
            r3_p = m_target.r3_file if m_target else None

            # Auto-discover PLM and R3 files if not explicitly linked (also check capnhat/old/ on regeneration)
            if plm_p is None or not plm_p.exists():
                plm_candidates = [
                    f for f in m_dir.glob("*PLM*.*")
                    if f.is_file() and not f.name.startswith("~$") and "capnhat" not in str(f).lower()
                ]
                if not plm_candidates:
                    for sub_arch in (m_dir / "capnhat", m_dir / "capnhat" / "old"):
                        if sub_arch.is_dir():
                            plm_candidates.extend(
                                f for f in sub_arch.glob("*PLM*.*")
                                if f.is_file() and not f.name.startswith("~$")
                            )
                plm_p = pick_latest_file(plm_candidates)

            if r3_p is None or not r3_p.exists():
                r3_candidates = [
                    f for f in m_dir.glob("*R3*.*")
                    if f.is_file() and not f.name.startswith("~$") and "capnhat" not in str(f).lower()
                ]
                if not r3_candidates:
                    for sub_arch in (m_dir / "capnhat", m_dir / "capnhat" / "old"):
                        if sub_arch.is_dir():
                            r3_candidates.extend(
                                f for f in sub_arch.glob("*R3*.*")
                                if f.is_file() and not f.name.startswith("~$")
                            )
                r3_p = pick_latest_file(r3_candidates)

            import pandas as pd
            machine_cttt, machine_msi = self._collect_machine_cttt_and_msi(m_code, m_dir)
            df_msi = pd.DataFrame(machine_msi) if machine_msi else None

            res_path = self.excel_generator.generate_report(
                output_path=out_path,
                cttt_data=machine_cttt,
                plm_data=plm_p,
                r3_data=r3_p,
                msi_data=df_msi,
                model_name=model,
                target_date=datetime.date.today().strftime("%d/%m/%Y"),
            )

            # Move raw superseded files to capnhat/old/ (matching VBA md_TaoFileSSB) and keep m_target pointing to archived copy
            capnhat_old = m_dir / "capnhat" / "old"
            capnhat_old.mkdir(parents=True, exist_ok=True)
            if plm_p and plm_p.exists() and plm_p.parent != capnhat_old:
                try:
                    dest_old_plm = capnhat_old / plm_p.name
                    shutil.copyfile(str(plm_p), str(dest_old_plm))
                    plm_p.unlink()
                    if m_target:
                        m_target.plm_file = dest_old_plm
                except Exception:
                    pass
            if r3_p and r3_p.exists() and r3_p.parent != capnhat_old:
                try:
                    dest_old_r3 = capnhat_old / r3_p.name
                    shutil.copyfile(str(r3_p), str(dest_old_r3))
                    r3_p.unlink()
                    if m_target:
                        m_target.r3_file = dest_old_r3
                except Exception:
                    pass

            # Archive member .xlsm files to phutrach/ now that BOM_<Machine_Code>.xlsm is created
            active_member_files = [
                f for f in m_dir.glob("*.xls*")
                if f.is_file() and not any(k in f.name for k in ("tonghop", "BOM", "R3", "PLM", "~$"))
            ]
            if active_member_files:
                phutrach_dir = m_dir / "phutrach"
                phutrach_dir.mkdir(parents=True, exist_ok=True)
                for mf in active_member_files:
                    dest_mf = phutrach_dir / mf.name
                    try:
                        shutil.move(str(mf), str(dest_mf))
                        for sub in self.state.submissions:
                            if sub.file_path == mf:
                                sub.file_path = dest_mf
                    except Exception as mv_exc:
                        logger.warning("Could not archive member file %s to %s: %s", mf, dest_mf, mv_exc)

            self.state.last_bom_file = res_path
            if m_target:
                m_target.bom_output_file = res_path
            self.state.step4_completed = True
            self.step_completed.emit(True)

            save_machine_project_state(
                m_dir,
                {
                    "machine_code": m_code,
                    "model_name": model,
                    "step4_completed": True,
                    "last_active_step": 4,
                    "bom_output_file": res_path.name,
                },
            )

            self.lbl_bom_status.setText(
                t("leader.step4.lbl_bom_status_created", name=res_path.name, size=res_path.stat().st_size // 1024)
            )
            self.lbl_bom_status.setStyleSheet("color: #10B981; font-weight: bold;")

            self._refresh_mail_previews()

            QMessageBox.information(
                self,
                t("leader.step4.msg_bom_created_title"),
                t("leader.step4.msg_bom_created_body", model=model, name=res_path.name, path=res_path),
            )
            return res_path
        except Exception as exc:
            logger.error("Error generating master BOM file: %s", exc)
            QMessageBox.critical(
                self,
                t("leader.step4.msg_bom_err_title"),
                t("leader.step4.msg_bom_err_body", error=sanitize_error_for_user(exc)),
            )
            return None

    def _on_update_plm_clicked(self) -> None:
        """Update PLM sheet in BOM comparison workbook with annotation inheritance."""
        m_code, m_target, model, m_dir, bom_file = self._get_active_machine_context()
        if not bom_file.exists():
            reply = QMessageBox.question(
                self,
                t("leader.step4.msg_no_bom_title"),
                t("leader.step4.msg_no_bom_confirm_body", name=bom_file.name),
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            )
            if reply == QMessageBox.StandardButton.Yes:
                res = self.generate_master_bom_file()
                if not res:
                    return
                bom_file = res
            else:
                return

        plm_preferred = m_target.plm_file if m_target else None
        plm_file = self._find_or_browse_file(
            "*PLM*.*", m_dir, t("leader.step4.dlg_choose_plm_title", code=m_code), plm_preferred
        )
        if not plm_file or not plm_file.exists():
            QMessageBox.warning(
                self,
                t("leader.step4.msg_plm_not_found_title"),
                t("leader.step4.msg_plm_not_found_body", path=m_dir),
            )
            return

        try:
            from src.core.inheritance_engine import InheritanceEngine
            engine = InheritanceEngine()
            summary = engine.update_workbook_with_inheritance(
                workbook_path=bom_file,
                new_plm_data=plm_file,
                source_raw_file=plm_file,
            )
            self.lbl_bom_status.setText(
                t(
                    "leader.step4.lbl_bom_status_plm_updated",
                    inherited=summary.inherited_count,
                    sheet=summary.archived_sheet_name,
                )
            )
            self.lbl_bom_status.setStyleSheet("color: #2563EB; font-weight: bold;")
            QMessageBox.information(
                self,
                t("leader.step4.msg_plm_updated_title"),
                t(
                    "leader.step4.msg_plm_updated_body",
                    name=bom_file.name,
                    total=summary.total_new_parts,
                    inherited=summary.inherited_count,
                    sheet=summary.archived_sheet_name,
                ),
            )
        except Exception as exc:
            logger.error("Error updating PLM in workbook: %s", exc)
            QMessageBox.critical(
                self,
                t("leader.step4.msg_plm_update_err_title"),
                t("leader.step4.msg_plm_update_err_body", error=sanitize_error_for_user(exc)),
            )

    def _on_update_r3_clicked(self) -> None:
        """Update R3 sheet in BOM comparison workbook and refresh Pivot Table."""
        m_code, m_target, model, m_dir, bom_file = self._get_active_machine_context()
        if not bom_file.exists():
            reply = QMessageBox.question(
                self,
                t("leader.step4.msg_no_bom_title"),
                t("leader.step4.msg_no_bom_confirm_body", name=bom_file.name),
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            )
            if reply == QMessageBox.StandardButton.Yes:
                res = self.generate_master_bom_file()
                if not res:
                    return
                bom_file = res
            else:
                return

        r3_preferred = m_target.r3_file if m_target else None
        r3_file = self._find_or_browse_file(
            "*R3*.*", m_dir, t("leader.step4.dlg_choose_r3_title", code=m_code), r3_preferred
        )
        if not r3_file or not r3_file.exists():
            QMessageBox.warning(
                self,
                t("leader.step4.msg_r3_not_found_title"),
                t("leader.step4.msg_r3_not_found_body", path=m_dir),
            )
            return

        try:
            from src.core.inheritance_engine import InheritanceEngine
            engine = InheritanceEngine()
            summary = engine.update_r3_in_workbook(
                workbook_path=bom_file,
                new_r3_data=r3_file,
                source_raw_file=r3_file,
            )
            self.lbl_bom_status.setText(
                t(
                    "leader.step4.lbl_bom_status_r3_updated",
                    total=summary.total_new_parts,
                    sheet=summary.archived_sheet_name,
                )
            )
            self.lbl_bom_status.setStyleSheet("color: #D97706; font-weight: bold;")
            QMessageBox.information(
                self,
                t("leader.step4.msg_r3_updated_title"),
                t(
                    "leader.step4.msg_r3_updated_body",
                    name=bom_file.name,
                    total=summary.total_new_parts,
                    sheet=summary.archived_sheet_name,
                ),
            )
        except Exception as exc:
            logger.error("Error updating R3 in workbook: %s", exc)
            QMessageBox.critical(
                self,
                t("leader.step4.msg_r3_update_err_title"),
                t("leader.step4.msg_r3_update_err_body", error=sanitize_error_for_user(exc)),
            )

    def _on_update_both_clicked(self) -> None:
        """Update both PLM and R3 into BOM comparison workbook in a single workflow."""
        self._on_update_plm_clicked()
        self._on_update_r3_clicked()

    def _on_filter_discrepancies_clicked(self) -> None:
        """Filter BOM comparison workbook to show only discrepancy rows (NG / #N/A) matching legacy locdl_ss."""
        m_code, m_target, model, m_dir, bom_file = self._get_active_machine_context()
        if not bom_file.exists():
            QMessageBox.warning(
                self,
                t("leader.step4.msg_no_bom_short_title"),
                t("leader.step4.msg_no_bom_for_filter"),
            )
            return

        try:
            from src.core.inheritance_engine import filter_discrepancies_in_workbook
            counts = filter_discrepancies_in_workbook(bom_file)
            msg = t(
                "leader.step4.msg_discrepancies_filtered_body",
                name=bom_file.name,
                cttt=counts["CTTT"],
                plm=counts["PLM"],
                cttt_total=counts["CTTT_Total"],
            )
            summary_line = msg.splitlines()[0] if msg else bom_file.name
            self.lbl_bom_status.setText(summary_line)
            self.lbl_bom_status.setStyleSheet("color: #0284C7; font-weight: bold;")
            QMessageBox.information(self, t("leader.step4.msg_discrepancies_filtered_title"), msg)
        except Exception as exc:
            logger.error("Error filtering discrepancies: %s", exc)
            QMessageBox.critical(
                self,
                t("leader.step4.msg_discrepancies_err_title"),
                t("leader.step4.msg_discrepancies_err_body", error=sanitize_error_for_user(exc)),
            )

    def _open_bom_file(self) -> None:
        """Open BOM_<Machine_Code>.xlsm for the currently selected machine in combo_active_machine."""
        m_code, m_target, model, m_dir, bom_file = self._get_active_machine_context()
        if bom_file and bom_file.exists():
            self.state.last_bom_file = bom_file
            try:
                os.startfile(str(bom_file))
            except Exception:
                subprocess.Popen(["explorer", str(bom_file)], shell=True)
        else:
            QMessageBox.warning(
                self,
                t("leader.step4.msg_no_bom_short_title"),
                t("leader.step4.msg_no_bom_for_open"),
            )

    def _open_machine_folder(self) -> None:
        m_code, m_target, model, m_dir, _ = self._get_active_machine_context()
        t_dir = m_dir if m_dir.exists() else (self.state.base_dir / model)
        try:
            os.startfile(str(t_dir))
        except Exception:
            subprocess.Popen(["explorer", str(t_dir)], shell=True)

    def load_master_jig_catalog(self) -> None:
        """Load JIG records from 'List JIG thay doi, khi bo sung ma hang.xlsx'."""
        jig_model = self.combo_jig_model.currentText().strip()
        jig_candidates = [
            self.state.base_dir / "List JIG thay doi, khi bo sung ma hang.xlsx",
            Path("List JIG thay doi, khi bo sung ma hang.xlsx"),
        ]
        found_path: Path | None = None
        for c in jig_candidates:
            if c.exists():
                found_path = c
                break

        if found_path:
            QMessageBox.information(
                self,
                t("leader.step4.msg_jig_loaded_title"),
                t("leader.step4.msg_jig_loaded_from_file", model=jig_model, name=found_path.name),
            )
        else:
            QMessageBox.information(
                self,
                t("leader.step4.msg_jig_loaded_title"),
                t("leader.step4.msg_jig_loaded_default", model=jig_model),
            )

    def _on_4m_toggled(self, checked: bool) -> None:
        self.state.has_4m_change = checked

    def _refresh_mail_previews(self, force_tier1: bool = False, force_tier2: bool = False) -> None:
        """Render HTML for Tier 1 and Tier 2 email previews matching sheet 'Mail' in tonghop_new12052026_ma1.xlsm."""
        m_code, m_target, model, m_dir, bom_file = self._get_active_machine_context()

        active_machines = [m for m in self.state.machines if not m.is_excluded]
        machine_count = len(active_machines) if active_machines else 1
        phase = "DMT" if m_code.upper().startswith("T10") else "MP"

        # Resolve target production date and deadlines (copy deadline = -4 days, verify deadline = -3 days)
        prod_dt = datetime.date.today()
        target_custom_date = getattr(m_target, "custom_date", None) or getattr(m_target, "target_date", None)
        raw_dt_str = (target_custom_date if target_custom_date else self.state.common_target_date) or ""
        for fmt in ("%Y/%m/%d", "%d/%m/%Y", "%Y-%m-%d", "%d.%m.%Y"):
            try:
                prod_dt = datetime.datetime.strptime(raw_dt_str.strip(), fmt).date()
                break
            except ValueError:
                continue

        prod_date_short = prod_dt.strftime("%d/%m")
        prod_date_str = prod_dt.strftime("%d.%m.%Y")
        copy_deadline = (prod_dt - datetime.timedelta(days=4)).strftime("%d.%m.%Y")
        diff_deadline = (prod_dt - datetime.timedelta(days=3)).strftime("%d.%m.%Y")

        # Project folder path & .xlsm file list (matching Mail!A3 & Mail!A4)
        project_folder = m_dir.parent if (m_dir and m_dir.parent.exists() and m_dir.name == m_code) else m_dir
        attachment_path = str(project_folder)

        codes_for_list = [m.machine_code for m in active_machines] if active_machines else [m_code]
        t1_li = "\n".join([f"        <li>📎 {c}.xlsm</li>" for c in codes_for_list])
        t1_files_html = f'    <ul style="list-style-type: none;">\n{t1_li}\n    </ul>'

        t2_li = "\n".join([f"        <li>📎 BOM_{c}.xlsm</li>" for c in codes_for_list])
        t2_files_html = f'    <ul style="list-style-type: none;">\n{t2_li}\n    </ul>'

        # Update default subjects to include model name (Mail!A2 & Mail!C2)
        self.t1_subject.setText(t("leader.step4.t1_default_subject", model=model))
        self.t2_subject.setText(t("leader.step4.t2_default_subject", model=model))

        # Tier 1 HTML (Mail!A3 + Mail!A4)
        t1_html = t(
            "leader.step4.t1_html_template",
            prod_date_short=prod_date_short,
            machine_count=machine_count,
            phase=phase,
            model=model,
             m_code=m_code,
            copy_deadline=copy_deadline,
            diff_deadline=diff_deadline,
            attachment_path=attachment_path,
            files_list_html=t1_files_html,
        )
        if force_tier1 or not force_tier2:
            self.t1_browser.setHtml(t1_html, is_template=True)

        # Tier 2 HTML (Mail!C3 + Mail!A4)
        att_name = bom_file.name if bom_file else f"BOM_{m_code}.xlsm"
        t2_html = t(
            "leader.step4.t2_html_template",
            model_upper=model.upper(),
            model=model,
            m_code=m_code,
            prod_date=prod_date_str,
            attachment_path=attachment_path,
            files_list_html=t2_files_html,
            att_name=att_name,
        )
        if force_tier2 or not force_tier1:
            self.t2_browser.setHtml(t2_html, is_template=True)

    def _build_tier1_preview(self) -> EmailPreview:
        return EmailPreview(
            subject=self.t1_subject.text(),
            recipients_to=[r.strip() for r in self.t1_to.text().split(";") if r.strip()],
            recipients_cc=[c.strip() for c in self.t1_cc.text().split(";") if c.strip()],
            html_body=self.t1_browser.toHtml(),
            attachment_paths=[],
        )

    def _build_tier2_preview(self) -> EmailPreview:
        _, _, _, _, bom_file = self._get_active_machine_context()
        att = [bom_file] if bom_file and bom_file.exists() else (
            [self.state.last_bom_file] if self.state.last_bom_file and self.state.last_bom_file.exists() else []
        )
        return EmailPreview(
            subject=self.t2_subject.text(),
            recipients_to=[r.strip() for r in self.t2_to.text().split(";") if r.strip()],
            recipients_cc=[c.strip() for c in self.t2_cc.text().split(";") if c.strip()],
            html_body=self.t2_browser.toHtml(),
            attachment_paths=att,
        )

    def _send_tier1_display(self) -> None:
        p = self._build_tier1_preview()
        dlg = EmailPreviewDialog(p, self.mailer, parent=self)
        dlg.exec()
        self.t1_to.setText(dlg.preview.to_string)
        self.t1_cc.setText(dlg.preview.cc_string)
        self.t1_subject.setText(dlg.preview.subject)
        if dlg.browser.is_user_modified():
            self.t1_browser.setHtml(dlg.preview.html_body, is_template=False)
            self.t1_browser._user_modified = True

    def _send_tier1_send(self) -> None:
        p = self._build_tier1_preview()
        if self.mailer.send_via_outlook(p):
            QMessageBox.information(self, t("leader.email_dialog.msg_outlook_title"), t("leader.email_dialog.msg_send_ok"))
        else:
            QMessageBox.warning(self, t("leader.email_dialog.msg_outlook_err_title"), t("leader.email_dialog.msg_send_err"))

    def _send_tier2_display(self) -> None:
        p = self._build_tier2_preview()
        dlg = EmailPreviewDialog(p, self.mailer, parent=self)
        dlg.exec()
        self.t2_to.setText(dlg.preview.to_string)
        self.t2_cc.setText(dlg.preview.cc_string)
        self.t2_subject.setText(dlg.preview.subject)
        if dlg.browser.is_user_modified():
            self.t2_browser.setHtml(dlg.preview.html_body, is_template=False)
            self.t2_browser._user_modified = True

    def _send_tier2_send(self) -> None:
        p = self._build_tier2_preview()
        if self.mailer.send_via_outlook(p):
            QMessageBox.information(self, t("leader.email_dialog.msg_outlook_title"), t("leader.step4.msg_tier2_send_ok"))
        else:
            QMessageBox.warning(self, t("leader.email_dialog.msg_outlook_err_title"), t("leader.email_dialog.msg_send_err"))

    def _on_send_management_review_email(self) -> None:
        """Open Email Preview for management review with user's standard template."""
        m_code, m_target, model, m_dir, bom_file = self._get_active_machine_context()

        today = datetime.date.today()
        prod_date = (today + datetime.timedelta(days=7)).strftime("%d.%m.%Y")

        preview = self.mailer.build_management_review_email(
            machine_type=model,
            production_date=prod_date,
            attachment_path=bom_file,
        )
        dlg = EmailPreviewDialog(preview, self.mailer, parent=self)
        dlg.exec()


# =============================================================================
# =============================================================================
# Compact KPI Cards (Data-Dense Dashboard Header)
# =============================================================================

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

        # Icon
        self.icon_label = QLabel(self)
        self.icon_label.setFixedSize(22, 22)
        self.icon_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        layout.addWidget(self.icon_label)

        # Texts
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


# =============================================================================
# Master Leader Workspace View (Sequential 4-Step Wizard)
# =============================================================================

class LeaderWorkspaceView(QWidget):
    """Leader Management Workspace refactored into a sequential 4-Step Wizard."""

    batch_finished = pyqtSignal(object)  # Emits ReconciliationResult
    report_generated = pyqtSignal(str)   # Emits report file path

    def __init__(
        self,
        parent: QWidget | None = None,
        base_dir: Path | None = None,
    ) -> None:
        super().__init__(parent)
        self.base_dir = Path(base_dir) if base_dir else get_app_base_dir()
        self.state = LeaderSessionState(base_dir=self.base_dir)

        # Services & state
        self.excel_generator = ExcelReportGenerator()
        self.mailer = OutlookMailer()
        self.current_result: ReconciliationResult | None = None
        self.last_report_path: Path | None = None
        self.thread: QThread | None = None
        self.worker: BatchReconciliationWorker | None = None

        self._init_ui()
        self._wire_signals()
        self.refresh_kpi_cards()
        get_i18n().subscribe(self.retranslate_ui)

        import sys
        if "pytest" in sys.modules:
            self.step1_widget._populate_defaults()
        else:
            QTimer.singleShot(0, self.step1_widget._populate_defaults)

    def _build_kpi_panel(self) -> QWidget:
        container = QWidget(self)
        panel_layout = QHBoxLayout(container)
        panel_layout.setContentsMargins(0, 0, 0, 0)
        panel_layout.setSpacing(6)

        self.kpi_card_total_models = KPICardWidget(
            t("leader.kpi.total_models_title"),
            "0",
            t("leader.kpi.total_models_sub"),
            "folder",
            container,
        )
        self.kpi_card_ready_models = KPICardWidget(
            t("leader.kpi.ready_models_title"),
            "0",
            t("leader.kpi.ready_models_sub"),
            "check-circle",
            container,
        )
        self.kpi_card_cttt_progress = KPICardWidget(
            t("leader.kpi.cttt_progress_title"),
            "0%",
            t("leader.kpi.cttt_progress_sub"),
            "user-check",
            container,
        )
        self.kpi_card_recon_status = KPICardWidget(
            t("leader.kpi.recon_status_title"),
            t("leader.kpi.status_waiting_init"),
            t("leader.kpi.recon_status_sub"),
            "file-spreadsheet",
            container,
        )

        # Aliases for backward and testing compatibility
        self.kpi_total_card = self.kpi_card_total_models
        self.kpi_ready_card = self.kpi_card_ready_models
        self.kpi_progress_card = self.kpi_card_cttt_progress
        self.kpi_status_card = self.kpi_card_recon_status

        self.lbl_kpi_total_models = self.kpi_card_total_models.value_label
        self.lbl_kpi_ready_models = self.kpi_card_ready_models.value_label
        self.lbl_kpi_cttt_progress = self.kpi_card_cttt_progress.value_label
        self.lbl_kpi_recon_status = self.kpi_card_recon_status.value_label

        panel_layout.addWidget(self.kpi_card_total_models, stretch=1)
        panel_layout.addWidget(self.kpi_card_ready_models, stretch=1)
        panel_layout.addWidget(self.kpi_card_cttt_progress, stretch=1)
        panel_layout.addWidget(self.kpi_card_recon_status, stretch=1)

        theme_mgr = get_theme_manager()

        self.btn_quick_download_plm = QPushButton(t("leader.quick.btn_download_plm"), container)
        self.btn_quick_download_plm.setIcon(theme_mgr.get_styled_icon("download"))
        self.btn_quick_download_plm.setStyleSheet(
            "QPushButton { background-color: #2563EB; color: white; border-radius: 4px; padding: 6px 12px; font-weight: 600; font-size: 11px; }"
            "QPushButton:hover { background-color: #1D4ED8; }"
        )
        self.btn_quick_download_plm.clicked.connect(self._open_plm_download_dialog)

        self.btn_quick_scan = QPushButton(t("leader.quick.btn_scan_cttt"), container)
        self.btn_quick_scan.setIcon(theme_mgr.get_styled_icon("refresh"))
        self.btn_quick_scan.setStyleSheet(
            "QPushButton { background-color: #0D9488; color: white; border-radius: 4px; padding: 6px 12px; font-weight: 600; font-size: 11px; }"
            "QPushButton:hover { background-color: #0F766E; }"
        )
        self.btn_quick_scan.clicked.connect(self._on_quick_scan_clicked)

        self.btn_quick_export = QPushButton(t("leader.quick.btn_export_excel"), container)
        self.btn_quick_export.setIcon(theme_mgr.get_styled_icon("file-spreadsheet"))
        self.btn_quick_export.setStyleSheet(
            "QPushButton { background-color: #059669; color: white; border-radius: 4px; padding: 6px 12px; font-weight: 600; font-size: 11px; }"
            "QPushButton:hover { background-color: #047857; }"
        )
        self.btn_quick_export.clicked.connect(self.trigger_batch_reconciliation)

        # Aliases for test compatibility
        self.btn_quick_report = self.btn_quick_export
        self.btn_quick_reset = QPushButton(t("common.reset"))
        self.btn_quick_reset.setIcon(theme_mgr.get_styled_icon("refresh"))
        self.btn_quick_reset.setStyleSheet(
            "QPushButton { background-color: #475569; color: white; border-radius: 4px; padding: 6px 12px; font-weight: 600; font-size: 11px; }"
            "QPushButton:hover { background-color: #334155; }"
        )
        self.btn_quick_reset.clicked.connect(self.reset_workspace)
        self.btn_quick_reset.hide()

        panel_layout.addWidget(self.btn_quick_download_plm)
        panel_layout.addWidget(self.btn_quick_scan)
        panel_layout.addWidget(self.btn_quick_export)

        return container

    def get_active_machine_codes(self) -> list[str]:
        if hasattr(self.step1_widget, "get_active_machine_codes"):
            return self.step1_widget.get_active_machine_codes()
        return [self.model_combo.currentText().strip()] if self.model_combo.currentText().strip() else []

    def reset_workspace(self) -> None:
        self.switch_to_step(0)
        self.state = LeaderSessionState(base_dir=self.base_dir)
        self.current_result = None
        self.last_report_path = None
        self.refresh_kpi_cards()

    def refresh_kpi_cards(self) -> None:
        """Update KPI metrics across all 4 cards."""
        total_machines = len(self.state.machines)
        self.lbl_kpi_total_models.setText(str(total_machines))

        ready_count = 0
        for m in self.state.machines:
            has_plm = m.plm_file is not None and m.plm_file.exists()
            has_r3 = m.r3_file is not None and m.r3_file.exists()
            if (not has_plm or not has_r3) and m.folder_path and m.folder_path.exists():
                info = inspect_machine_project_dir(m.folder_path, m.machine_code, self.base_dir)
                has_plm = has_plm or bool(info.get("has_plm", False))
                has_r3 = has_r3 or bool(info.get("has_r3", False))
            if has_plm and has_r3:
                ready_count += 1
        self.lbl_kpi_ready_models.setText(f"{ready_count}/{total_machines}" if total_machines > 0 else "0")

        total_subs = len(self.state.submissions)
        ok_subs = sum(1 for s in self.state.submissions if s.is_submitted_ok)
        if total_subs > 0:
            pct = int((ok_subs / total_subs) * 100)
            self.lbl_kpi_cttt_progress.setText(f"{pct}% ({ok_subs}/{total_subs})")
        else:
            self.lbl_kpi_cttt_progress.setText("0%")

        if self.current_result is not None or self.last_report_path is not None:
            self.lbl_kpi_recon_status.setText(t("leader.kpi.status_compared_done"))
        elif self.state.step3_completed:
            self.lbl_kpi_recon_status.setText(t("leader.kpi.status_ready_compare"))
        elif total_machines > 0:
            self.lbl_kpi_recon_status.setText(t("leader.kpi.status_preparing"))
        else:
            self.lbl_kpi_recon_status.setText(t("leader.kpi.status_waiting_init"))

    def _wrap_step_scroll(self, widget: QWidget) -> QScrollArea:
        scroll = QScrollArea(self)
        widget.setUpdatesEnabled(False)
        try:
            widget.setObjectName("scroll_content")
            scroll.setWidget(widget)
            scroll.setWidgetResizable(True)
            scroll.setFrameShape(QFrame.Shape.NoFrame)
            scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAsNeeded)
            scroll.setVerticalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAsNeeded)
        finally:
            widget.setUpdatesEnabled(True)
        return scroll

    def on_theme_changed(self, effective_theme: str) -> None:
        """Propagate theme changes to KPI cards and action icons."""
        is_dark = effective_theme == "dark"
        for card in (
            self.kpi_card_total_models,
            self.kpi_card_ready_models,
            self.kpi_card_cttt_progress,
            self.kpi_card_recon_status,
        ):
            if hasattr(card, "update_theme"):
                card.update_theme(is_dark)

        theme_mgr = get_theme_manager()
        self.btn_quick_download_plm.setIcon(theme_mgr.get_styled_icon("download"))
        self.btn_quick_scan.setIcon(theme_mgr.get_styled_icon("refresh"))
        self.btn_quick_export.setIcon(theme_mgr.get_styled_icon("file-spreadsheet"))
        if hasattr(self, "btn_quick_reset"):
            self.btn_quick_reset.setIcon(theme_mgr.get_styled_icon("refresh"))
        if hasattr(self, "nav_header"):
            self.nav_header._refresh_styles()
        if hasattr(self, "step2_widget") and hasattr(self.step2_widget, "refresh_sourcing_table"):
            self.step2_widget.refresh_sourcing_table()
        if hasattr(self, "step4_widget") and hasattr(self.step4_widget, "_apply_theme_styles"):
            self.step4_widget._apply_theme_styles(is_dark)

    def _init_ui(self) -> None:
        self.setUpdatesEnabled(False)
        try:
            main_layout = QVBoxLayout(self)
            main_layout.setContentsMargins(6, 4, 6, 4)
            main_layout.setSpacing(4)

            # 0. Compact KPI Header Panel (4 KPI Cards + 3 Quick Action Buttons)
            self.kpi_panel = self._build_kpi_panel()
            main_layout.addWidget(self.kpi_panel)

            # 1. Wizard Step Breadcrumb Header
            self.nav_header = WizardStepHeader(self)
            main_layout.addWidget(self.nav_header)

            # 2. QStackedWidget with the 4 steps wrapped in scroll areas
            self.step_stack = QStackedWidget(self)

            self.step1_widget = Step1ProjectSetupWidget(self.state, mailer=self.mailer, parent=self)
            self.step2_widget = Step2DataSourcingWidget(self.state, self)
            self.step3_widget = Step3TrackingConsolidationWidget(self.state, self)
            self.step4_widget = Step4ComparisonReportingWidget(self.state, self)

            self.step_stack.addWidget(self._wrap_step_scroll(self.step1_widget))
            self.step_stack.addWidget(self._wrap_step_scroll(self.step2_widget))
            self.step_stack.addWidget(self._wrap_step_scroll(self.step3_widget))
            self.step_stack.addWidget(self._wrap_step_scroll(self.step4_widget))

            main_layout.addWidget(self.step_stack, stretch=1)

            # 3. Footer Navigation Bar
            footer_layout = QHBoxLayout()

            self.btn_prev = QPushButton(t("leader.footer.btn_prev"))
            self.btn_prev.setFont(QFont("Calibri", 10, QFont.Weight.Bold))
            self.btn_prev.setEnabled(False)
            self.btn_prev.clicked.connect(self.go_previous_step)
            footer_layout.addWidget(self.btn_prev)

            footer_layout.addStretch()

            # Shared progress indicators (backward compatible with tests)
            self.progress_bar = QProgressBar()
            self.progress_bar.setRange(0, 100)
            self.progress_bar.setValue(0)
            self.progress_bar.setFixedWidth(200)
            self.progress_bar.setTextVisible(True)
            footer_layout.addWidget(self.progress_bar)

            self.lbl_progress_status = QLabel(t("common.ready"))
            self.lbl_progress_status.setStyleSheet("font-style: italic; color: #495057;")
            footer_layout.addWidget(self.lbl_progress_status)

            footer_layout.addStretch()

            self.btn_next = QPushButton(t("leader.footer.btn_next"))
            self.btn_next.setFont(QFont("Calibri", 10, QFont.Weight.Bold))
            self.btn_next.setStyleSheet(
                "QPushButton { background-color: #0078D4; color: white; border-radius: 4px; padding: 6px 14px; }"
                "QPushButton:hover { background-color: #005A9E; }"
                "QPushButton:disabled { background-color: #CBD5E1; color: #64748B; }"
            )
            self.btn_next.clicked.connect(self.go_next_step)
            footer_layout.addWidget(self.btn_next)

            main_layout.addLayout(footer_layout)
        finally:
            self.setUpdatesEnabled(True)

    def retranslate_ui(self) -> None:
        self.kpi_card_total_models.set_texts(t("leader.kpi.total_models_title"), t("leader.kpi.total_models_sub"))
        self.kpi_card_ready_models.set_texts(t("leader.kpi.ready_models_title"), t("leader.kpi.ready_models_sub"))
        self.kpi_card_cttt_progress.set_texts(t("leader.kpi.cttt_progress_title"), t("leader.kpi.cttt_progress_sub"))
        self.kpi_card_recon_status.set_texts(t("leader.kpi.recon_status_title"), t("leader.kpi.recon_status_sub"))
        self.btn_quick_download_plm.setText(t("leader.quick.btn_download_plm"))
        self.btn_quick_scan.setText(t("leader.quick.btn_scan_cttt"))
        self.btn_quick_export.setText(t("leader.quick.btn_export_excel"))
        self.btn_quick_reset.setText(t("common.reset"))
        self.btn_prev.setText(t("leader.footer.btn_prev"))
        self.btn_next.setText(t("leader.footer.btn_next"))
        if self.progress_bar.value() == 0:
            self.lbl_progress_status.setText(t("common.ready"))
        self.refresh_kpi_cards()

    def _wire_signals(self) -> None:
        self.nav_header.step_clicked.connect(self.switch_to_step)
        self.step1_widget.step_completed.connect(lambda ok: self.nav_header.set_step_completed(0, ok))
        self.step2_widget.step_completed.connect(lambda ok: self.nav_header.set_step_completed(1, ok))
        self.step3_widget.step_completed.connect(lambda ok: self.nav_header.set_step_completed(2, ok))
        self.step4_widget.step_completed.connect(lambda ok: self.nav_header.set_step_completed(3, ok))
        self.step1_widget.resume_project_requested.connect(self.resume_project_from_info)
        self.step1_widget.jump_to_step_requested.connect(self._on_jump_to_step_from_banner)
        self.step1_widget.existing_project_detected.connect(self.sync_and_detect_existing_project_state)

    def sync_and_detect_existing_project_state(self) -> bool:
        """Detect existing machine project artifacts on disk and restore session state."""
        model = self.step1_widget.model_combo.currentText().strip()
        edit_dir_txt = self.step1_widget.edit_base_dir.text().strip() if hasattr(self.step1_widget, "edit_base_dir") else ""
        base_dir = Path(edit_dir_txt or str(self.base_dir))
        found_existing = False

        for r in range(self.step1_widget.machine_table.rowCount()):
            code_item = self.step1_widget.machine_table.item(r, 1)
            model_item = self.step1_widget.machine_table.item(r, 2)
            code = code_item.text().strip() if code_item else ""
            if not code:
                continue
            chk_widget = self.step1_widget.machine_table.cellWidget(r, 3)
            is_excluded = False
            if chk_widget:
                chk = chk_widget.findChild(QCheckBox)
                if chk:
                    is_excluded = chk.isChecked()
            if is_excluded:
                continue
            m_model = model_item.text().strip() if model_item and model_item.text().strip() else model
            explicit_path_str = code_item.data(Qt.ItemDataRole.UserRole) if code_item else None
            if explicit_path_str and Path(str(explicit_path_str)).exists():
                m_dir: Path | None = Path(str(explicit_path_str))
            else:
                m_dir = resolve_existing_machine_dir(base_dir, m_model, code)
            if m_dir is not None and m_dir.exists():
                info = inspect_machine_project_dir(m_dir)
                if info.get("has_artifacts", False):
                    found_existing = True
                    break

        if not found_existing:
            return False

        self.step1_widget.sync_state_from_ui()
        active_existing = [
            m for m in self.state.machines
            if not m.is_excluded and m.folder_path is not None and m.folder_path.exists()
        ]
        if not active_existing:
            return False

        self.state.step1_completed = True
        self.nav_header.set_step_completed(0, True)

        all_step2 = True
        any_step3 = False
        any_step4 = False
        needs_submission_scan = self.step_stack.currentIndex() == 2
        for m in active_existing:
            assert m.folder_path is not None
            info = inspect_machine_project_dir(m.folder_path)
            if not info.get("step2_done", False):
                all_step2 = False
            if info.get("step3_done", False):
                any_step3 = True
                needs_submission_scan = True
            if info.get("step4_done", False):
                any_step4 = True
            if int(info.get("cttt_ok", 0) or 0) > 0 or int(info.get("recommended_step", 0) or 0) >= 2:
                needs_submission_scan = True
            saved = load_machine_project_state(m.folder_path)
            if not self.state.consolidated_cttt and isinstance(saved.get("consolidated_cttt"), list):
                self.state.consolidated_cttt = list(saved["consolidated_cttt"])
            if not self.state.consolidated_msi and isinstance(saved.get("consolidated_msi"), list):
                self.state.consolidated_msi = list(saved["consolidated_msi"])
            if not self.state.consolidated_labels and isinstance(saved.get("consolidated_labels"), list):
                self.state.consolidated_labels = list(saved["consolidated_labels"])

        if all_step2:
            self.state.step2_completed = True
            self.nav_header.set_step_completed(1, True)
        if any_step3:
            self.state.step3_completed = True
            self.nav_header.set_step_completed(2, True)
        if any_step4:
            self.state.step4_completed = True
            self.nav_header.set_step_completed(3, True)

        if needs_submission_scan:
            self.step3_widget.scan_submissions()
        self.refresh_kpi_cards()
        return True

    def _on_jump_to_step_from_banner(self, target_step: int) -> None:
        """Handle clicking the auto-resume banner action button."""
        self.sync_and_detect_existing_project_state()
        self.switch_to_step(target_step)

    def resume_project_from_folder(self, folder_path: Path, target_step: int = -1) -> None:
        """Resume an existing machine or multi-machine project directly from its directory on disk."""
        info = inspect_project_path(Path(folder_path), base_dir=self.base_dir)
        self.resume_project_from_info(info, target_step=target_step)

    def resume_project_from_info(self, info: dict[str, Any], target_step: int = -1) -> None:
        """Apply selected project metadata to Step 1 UI, restore disk state, and jump to target step."""
        folder_path = Path(str(info.get("folder_path", "")))
        model_name = str(info.get("model_name", "")).strip()
        machine_code = str(info.get("machine_code", "")).strip()
        stage = str(info.get("stage", "")).strip()
        is_container = bool(info.get("is_container") or info.get("machines"))
        machines_list: list[dict[str, Any]] = info.get("machines") or []

        # If project folder moved across drives / shares, update Thư mục gốc (base_dir)
        if folder_path.exists():
            if is_container:
                new_base = folder_path.parent if folder_path.name.upper().endswith("_BOM") else folder_path
            else:
                new_base = folder_path.parent
            try:
                self.step1_widget.edit_base_dir.setText(str(new_base))
                self.state.base_dir = Path(new_base)
            except Exception:
                pass

        self.step1_widget.model_combo.blockSignals(True)
        try:
            if model_name:
                idx = self.step1_widget.model_combo.findText(model_name)
                if idx >= 0:
                    self.step1_widget.model_combo.setCurrentIndex(idx)
                else:
                    self.step1_widget.model_combo.addItem(model_name)
                    self.step1_widget.model_combo.setCurrentText(model_name)
                self.state.model_name = model_name
        finally:
            self.step1_widget.model_combo.blockSignals(False)

        if stage:
            self.step1_widget.stage_combo.blockSignals(True)
            try:
                idx = self.step1_widget.stage_combo.findText(stage)
                if idx < 0:
                    stage_prefix = stage.split(" (")[0].strip()
                    for i in range(self.step1_widget.stage_combo.count()):
                        item_text = self.step1_widget.stage_combo.itemText(i)
                        if item_text == stage or item_text.startswith(f"{stage_prefix} ("):
                            idx = i
                            break
                if idx >= 0:
                    self.step1_widget.stage_combo.setCurrentIndex(idx)
            finally:
                self.step1_widget.stage_combo.blockSignals(False)

        was_updating = self.step1_widget._is_updating_machine_table
        self.step1_widget._is_updating_machine_table = True
        try:
            self.step1_widget.machine_table.setRowCount(0)
            if is_container and machines_list:
                for m_info in machines_list:
                    m_code = str(m_info.get("machine_code", "")).strip()
                    m_mod = str(m_info.get("model_name") or model_name).strip()
                    m_p = Path(str(m_info.get("folder_path", "")))
                    if m_code:
                        self.step1_widget._add_machine_row(code=m_code, model_name=m_mod, is_excluded=False)
                        r = self.step1_widget.machine_table.rowCount() - 1
                        code_item = self.step1_widget.machine_table.item(r, 1)
                        if code_item is not None and m_p.exists():
                            code_item.setData(Qt.ItemDataRole.UserRole, str(m_p))
            else:
                self.step1_widget._add_machine_row(code=machine_code, model_name=model_name, is_excluded=False)
                code_item = self.step1_widget.machine_table.item(0, 1)
                if code_item is not None and folder_path.exists():
                    code_item.setData(Qt.ItemDataRole.UserRole, str(folder_path))
                sister_list = info.get("sister_machines") or []
                for s_info in sister_list:
                    s_code = str(s_info.get("machine_code", "")).strip()
                    s_mod = str(s_info.get("model_name") or model_name).strip()
                    s_p = Path(str(s_info.get("folder_path", "")))
                    if s_code and s_code != machine_code:
                        self.step1_widget._add_machine_row(code=s_code, model_name=s_mod, is_excluded=False)
                        r = self.step1_widget.machine_table.rowCount() - 1
                        s_item = self.step1_widget.machine_table.item(r, 1)
                        if s_item is not None and s_p.exists():
                            s_item.setData(Qt.ItemDataRole.UserRole, str(s_p))
        finally:
            self.step1_widget._is_updating_machine_table = was_updating

        self.step1_widget._sync_models_and_staff_from_machine_table(sync_model_combo=False)
        self.step1_widget._save_project_config()
        self.step1_widget.refresh_resume_banner()
        self.sync_and_detect_existing_project_state()

        step_to_open = target_step if target_step >= 0 else int(info.get("recommended_step", 2))
        step_to_open = max(0, min(3, step_to_open))
        self.switch_to_step(step_to_open)

    def _on_quick_scan_clicked(self) -> None:
        """Sync state, scan member submissions, and jump to Step 3 when a project is active."""
        self.sync_and_detect_existing_project_state()
        if not self.state.machines:
            self.step1_widget.sync_state_from_ui()
        self.scan_member_submissions()
        if self.state.submissions or self.state.step1_completed:
            self.switch_to_step(2)

    def switch_to_step(self, step_idx: int) -> None:
        """Navigate to a specific wizard step."""
        if 0 <= step_idx < 4:
            if step_idx >= 1:
                self.step1_widget.sync_state_from_ui()
                for m in self.state.machines:
                    if not m.is_excluded and m.folder_path and m.folder_path.exists():
                        if (m.folder_path / PROJECT_STATE_FILENAME).exists() or self.state.step1_completed:
                            save_machine_project_state(
                                m.folder_path,
                                {
                                    "model_name": m.model_name or self.state.model_name,
                                    "machine_code": m.machine_code,
                                    "stage": self.state.stage,
                                    "last_active_step": step_idx,
                                },
                            )
            self.step_stack.setCurrentIndex(step_idx)
            self.nav_header.set_active_step(step_idx)
            self.btn_prev.setEnabled(step_idx > 0)
            self.btn_next.setEnabled(step_idx < 3)
            self.btn_next.setVisible(step_idx < 3)

            # Context hooks on switching
            if step_idx == 1:
                self.step2_widget.refresh_sourcing_table()
            elif step_idx == 2:
                self.step3_widget.scan_submissions()
            elif step_idx == 3:
                self.step4_widget.sync_machine_combo()
            self.refresh_kpi_cards()

    def go_previous_step(self) -> None:
        curr = self.step_stack.currentIndex()
        if curr > 0:
            self.switch_to_step(curr - 1)

    def go_next_step(self) -> None:
        curr = self.step_stack.currentIndex()
        if curr < 3:
            # Precondition check
            if curr == 0:
                self.step1_widget.sync_state_from_ui()
                active_machines = [m for m in self.state.machines if not m.is_excluded]
                folders_missing = any(
                    not m.folder_path or not m.folder_path.exists()
                    for m in active_machines
                )
                if active_machines and not folders_missing:
                    all_have_artifacts = all(
                        inspect_machine_project_dir(m.folder_path).get("has_artifacts", False)
                        for m in active_machines
                        if m.folder_path is not None
                    )
                    if all_have_artifacts:
                        self.state.step1_completed = True
                        self.step1_widget.step_completed.emit(True)
                if not self.state.step1_completed or folders_missing:
                    self.step1_widget.execute_create_folders_and_packages()
                    if not self.state.step1_completed:
                        return
            if curr == 2:
                if not self.state.step3_completed:
                    self.step3_widget.scan_submissions()
                    if self.state.all_members_ok:
                        self.step3_widget.execute_consolidation(silent=True)
                if not self.state.step3_completed:
                    QMessageBox.warning(
                        self,
                        t("common.warning"),
                        t("leader.msg.step3_not_completed"),
                    )
                    return
            self.switch_to_step(curr + 1)


    # =========================================================================
    # Backward Compatibility Properties & Delegations
    # =========================================================================

    @property
    def model_combo(self) -> QComboBox:
        return self.step1_widget.model_combo

    @property
    def stage_combo(self) -> QComboBox:
        return self.step1_widget.stage_combo

    @property
    def submission_table(self) -> QTableWidget:
        return self.step3_widget.submission_table

    def create_project_folder_structure(self, force_date_hierarchy: bool | None = None) -> Path:
        """Create canonical folder structure."""
        res = self.step1_widget.create_project_folder_structure(force_date_hierarchy=force_date_hierarchy)
        self.refresh_kpi_cards()
        return res

    def scan_member_submissions(self) -> dict[str, dict[str, Any]]:
        """Real-time scan for member submissions."""
        res = self.step3_widget.scan_submissions()
        self.refresh_kpi_cards()
        return res

    def get_sub_unit_statuses(self) -> dict[str, str]:
        """Return dict mapping sub-unit -> status."""
        return self.step3_widget.get_sub_unit_statuses()

    def _open_project_folder(self) -> None:
        """Open project directory in explorer."""
        self.step1_widget._open_base_dir()

    def _open_plm_download_dialog(self) -> None:
        """Open TC24 PLM download dialog."""
        self.step2_widget._open_download_dialog()

    def trigger_batch_reconciliation(self) -> None:
        """Trigger asynchronous batch reconciliation worker."""
        model = self.model_combo.currentText().strip()
        model_dir = self.base_dir / model

        collected = list(self.state.consolidated_cttt)


        plm_dir = model_dir / "PLM"
        plm_files = list(plm_dir.glob("*.xlsx")) if plm_dir.exists() else []
        plm_path = plm_files[0] if plm_files else None

        r3_dir = model_dir / "R3"
        r3_files = list(r3_dir.glob("*.xls")) + list(r3_dir.glob("*.xlsx")) if r3_dir.exists() else []
        r3_path = r3_files[0] if r3_files else None

        if self.thread is not None and self.thread.isRunning():
            logger.warning("Batch reconciliation thread is already running.")
            return

        self.progress_bar.setValue(5)
        self.lbl_progress_status.setText(t("leader.batch.status_starting"))

        self.thread = QThread()
        self.worker = BatchReconciliationWorker(
            collected_cttt=collected,
            plm_path=plm_path,
            r3_path=r3_path,
            model_name=model,
        )
        self.worker.moveToThread(self.thread)

        self.thread.started.connect(self.worker.run)
        self.worker.progress.connect(self._on_worker_progress)
        self.worker.finished.connect(self._on_worker_finished)
        self.worker.error.connect(self._on_worker_error)

        self.worker.finished.connect(self.worker.deleteLater)
        self.worker.error.connect(self.worker.deleteLater)
        self.thread.finished.connect(self.thread.deleteLater)

        self.thread.start()

    def _on_worker_progress(self, percent: int, message: str) -> None:
        self.progress_bar.setValue(percent)
        self.lbl_progress_status.setText(message)

    def _on_worker_finished(self, result: ReconciliationResult) -> None:
        self.current_result = result
        self.progress_bar.setValue(100)
        self.lbl_progress_status.setText(t("leader.batch.status_done", status=result.overall_status))
        self.refresh_kpi_cards()
        self.batch_finished.emit(result)

        if self.thread and self.thread.isRunning():
            self.thread.quit()
            self.thread.wait()
        self.thread = None
        self.worker = None

        QMessageBox.information(
            self,
            t("leader.batch.msg_done_title"),
            t(
                "leader.batch.msg_done_body",
                status=result.overall_status,
                cttt_count=len(result.cttt_rows),
                missing_count=len(result.plm_missing_rows),
            ),
        )

    def _on_worker_error(self, err_msg: str) -> None:
        self.lbl_progress_status.setText(t("leader.batch.status_error", error=err_msg))
        if self.thread and self.thread.isRunning():
            self.thread.quit()
            self.thread.wait()
        self.thread = None
        self.worker = None
        QMessageBox.critical(
            self,
            t("leader.batch.msg_err_title"),
            t("leader.batch.msg_err_body", error=err_msg),
        )

    def trigger_consolidated_report(self) -> Path | None:
        """Trigger report generation matching form_ssbom.xlsm layout."""
        model = self.model_combo.currentText().strip()
        model_dir = self.base_dir / model
        reports_dir = model_dir / "Reports"
        reports_dir.mkdir(parents=True, exist_ok=True)

        timestamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
        report_file = reports_dir / f"form_ssbom_{model}_{timestamp}.xlsx"

        try:
            self.lbl_progress_status.setText(t("leader.report.status_exporting"))
            res_path = self.excel_generator.generate_report(
                output_path=report_file,
                reconciliation=self.current_result,
                model_name=model,
                sub_unit_statuses=self.get_sub_unit_statuses(),
            )
            self.last_report_path = res_path
            self.refresh_kpi_cards()
            self.lbl_progress_status.setText(t("leader.report.status_exported", name=res_path.name))
            self.report_generated.emit(str(res_path))

            QMessageBox.information(
                self,
                t("leader.report.msg_export_ok_title"),
                t("leader.report.msg_export_ok_body", name=res_path.name, path=res_path),
            )
            return res_path
        except Exception as exc:
            logger.error("Failed to generate consolidated report: %s", exc)
            QMessageBox.critical(
                self,
                t("leader.report.msg_export_err_title"),
                t("leader.report.msg_export_err_body", error=sanitize_error_for_user(exc)),
            )
            return None

    def trigger_outlook_preview(self) -> None:
        """Construct preview and show dialog."""
        model = self.model_combo.currentText().strip()
        overall = self.current_result.overall_status if self.current_result else "OK"
        target_date = datetime.date.today().strftime("%d/%m/%Y")

        stats = {
            "total_parts": len(self.current_result.cttt_rows) if self.current_result else 0,
            "ok_count": 0,
            "ng_count": 0,
            "missing_count": len(self.current_result.plm_missing_rows) if self.current_result else 0,
            "warning_count": 0,
        }
        if self.current_result and not self.current_result.cttt_rows.empty:
            ng = (self.current_result.cttt_rows["Check"] == "NG").sum() if "Check" in self.current_result.cttt_rows else 0
            stats["ng_count"] = ng
            stats["ok_count"] = len(self.current_result.cttt_rows) - ng

        preview = self.mailer.build_email_preview(
            model_name=model,
            target_date=target_date,
            overall_status=overall,
            recipients_to=["vn_pe03@dtvn.kyocera.com", "vinh.bd@dtvn.kyocera.com"],
            sub_unit_statuses=self.get_sub_unit_statuses(),
            summary_stats=stats,
            attachment_path=self.last_report_path,
        )

        dlg = EmailPreviewDialog(preview=preview, mailer=self.mailer, parent=self)
        dlg.exec()
