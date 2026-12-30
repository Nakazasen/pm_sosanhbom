"""Pure-Python domain models & constants for the 4-step Leader Wizard workspace.

Extracted from `src/gui/leader_view.py` so services, workers, and unit tests can
import session models without pulling in PyQt6 widgets.
"""

from __future__ import annotations

from dataclasses import dataclass, field
import datetime
from enum import Enum
from pathlib import Path
import re
from typing import Any, Optional, Sequence

from src.core.path_utils import (
    get_canonical_default_workspace_dir,
    is_canonical_so_sanh_root,
)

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

DOS_RESERVED_DEVICE_NAMES = {
    "CON", "PRN", "AUX", "NUL",
    "COM1", "COM2", "COM3", "COM4", "COM5", "COM6", "COM7", "COM8", "COM9",
    "LPT1", "LPT2", "LPT3", "LPT4", "LPT5", "LPT6", "LPT7", "LPT8", "LPT9",
}


def sanitize_machine_code(code: str) -> str:
    """Sanitize machine code to remove path traversal and Windows forbidden characters."""
    cleaned = re.sub(r'[\/\\:\*\?"<>|]', "", code)
    cleaned = re.sub(r"\.{2,}", "", cleaned).strip()
    if not cleaned:
        cleaned = "DEFAULT_MACHINE"
    if cleaned.upper() in DOS_RESERVED_DEVICE_NAMES:
        cleaned = f"M_{cleaned}"
    return cleaned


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


@dataclass
class MachineKanbanStatus:
    """Snapshot of a machine's Master BOM and source data readiness for Step 4 Kanban."""

    machine_code: str
    model_name: str
    folder_path: Path
    bom_file: Path | None = None
    has_master_bom: bool = False
    bom_size_kb: int = 0
    bom_mtime_str: str = ""
    has_plm: bool = False
    has_r3: bool = False
    plm_file: Path | None = None
    r3_file: Path | None = None
    member_count: int = 0


def _get_default_leader_base_dir() -> Path:
    """Return normalized canonical cross-factory workspace root without blocking on offline UNC."""
    return get_canonical_default_workspace_dir()


def _resolve_download_default_dir(
    base_dir: Path,
    model_name: str | None = None,
    active_models: Sequence[str] | None = None,
) -> Path:
    """Resolve the default project destination directory passed to PLMDownloadDialog.

    Only appends ``/<model>`` when ``base_dir`` itself is the canonical multi-model root
    (``SO SANH PLM-CTTT-R3``) and active machines target a single model. Never appends
    ``/<model>`` onto an already-specific project folder (e.g. ``...\\LEO\\DMT_BOM``).
    """
    clean_base = Path(base_dir)
    if not is_canonical_so_sanh_root(clean_base):
        return clean_base

    distinct: list[str] = []
    seen_keys: set[str] = set()
    for mod in active_models or ():
        mc = str(mod or "").strip()
        if not mc:
            continue
        mk = "".join(mc.split()).upper()
        if mk not in seen_keys:
            seen_keys.add(mk)
            distinct.append(mc)

    if len(distinct) == 1:
        return clean_base / distinct[0]
    if len(distinct) == 0:
        fb_mod = str(model_name or "").strip()
        if fb_mod:
            return clean_base / fb_mod
    return clean_base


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

    def reset_in_place(self, *, base_dir: Optional[Path] = None) -> None:
        """Reset all session fields in-place so shared widget references stay bound."""
        fresh = LeaderSessionState(
            base_dir=base_dir if base_dir is not None else _get_default_leader_base_dir()
        )
        self.model_name = fresh.model_name
        self.stage = fresh.stage
        self.base_dir = fresh.base_dir
        self.machines.clear()
        self.staff_roster.clear()
        self.step1_completed = False
        self.date_mode_common = fresh.date_mode_common
        self.common_target_date = fresh.common_target_date
        self.step2_completed = False
        self.submissions.clear()
        self.all_members_ok = False
        self.step3_completed = False
        self.consolidated_cttt.clear()
        self.consolidated_msi.clear()
        self.consolidated_labels.clear()
        self.selected_jig_model = fresh.selected_jig_model
        self.has_4m_change = False
        self.evaluation_4m = fresh.evaluation_4m
        self.ktsx_reviewer = ""
        self.step4_completed = False
        self.last_bom_file = None
        self.use_date_hierarchy = False
        self.current_model_dir = None
