"""Visual Tree BOM Filter Builder Dialog.

Enables engineers and leaders to build PLM BOM decomposition rules visually:
1. Load a Full PLM BOM Excel file (14-column standard).
2. Render an interactive, multi-level hierarchical tree (QTreeWidget).
3. Expand / collapse by levels, search parts, and inspect sub-assemblies.
4. Directly select Phantom assemblies or units on the tree to:
   - Keep assembly, prune child components (Rule 2)
   - Prune assembly and child components entirely (Rule 1/4)
5. Live Simulation Preview: See which sub-assemblies are dimmed or hidden in real-time,
   along with row count reduction KPIs.
6. Extract and persist rules directly into the shared SQLite database (bolocbom_rules).
"""

from __future__ import annotations

import logging
from pathlib import Path
import re
from typing import Any
import unicodedata

from PyQt6.QtCore import QTimer, Qt, pyqtSignal
from PyQt6.QtGui import QBrush, QColor, QFont, QKeyEvent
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
    QHeaderView,
    QLabel,
    QLineEdit,
    QMessageBox,
    QPushButton,
    QSplitter,
    QTabWidget,
    QTableWidget,
    QTableWidgetItem,
    QTreeWidget,
    QTreeWidgetItem,
    QVBoxLayout,
    QWidget,
)

from src.core.bom_filter_manager import BOMFilterManager, get_bom_filter_manager
from src.core.models import BOMNode, BOMTree
from src.core.tree_parser import BOMTreeParser
from src.gui.async_scan import GenerationalScanController, should_run_async
from src.gui.styles import (
    apply_smart_dialog_geometry,
    auto_fit_table_columns,
    ensure_window_fits_screen,
    get_theme_manager,
    setup_interactive_table,
)
from src.services.machine_dict_service import MachineDictService, get_machine_dict_service
from src.core.path_utils import get_app_base_dir, safe_dialog_start_dir
from src.ui.i18n import get_i18n, sanitize_error_for_user, t

logger = logging.getLogger(__name__)


class _LocalizedActionDisplayDict(dict):
    """Dynamic dictionary mapping action codes to localized display labels via t()."""

    _KEY_MAP = {
        "none": "bom_visual.action_none",
        "prune_children": "bom_visual.action_prune_children",
        "prune_node": "bom_visual.action_prune_node",
    }

    def __getitem__(self, key: str) -> str:
        i18n_key = self._KEY_MAP.get(key)
        if i18n_key:
            return t(i18n_key)
        return super().__getitem__(key)

    def get(self, key: str, default: Any = None) -> Any:
        i18n_key = self._KEY_MAP.get(key)
        if i18n_key:
            return t(i18n_key)
        return super().get(key, default)


ACTION_DISPLAY_TEXT: dict[str, str] = _LocalizedActionDisplayDict()


LEVEL_REGEX = re.compile(
    r"(?<![a-zA-Z0-9_-])(?:(?:level|lvl|cấp|cap)\s*[:=]?|[lL]\s*[:=]?)\s*([0-9]|1[0-9]|20)(?![a-zA-Z0-9_-])",
    re.IGNORECASE,
)


def _normalize_vietnamese(text: str) -> str:
    """Normalize Vietnamese accented text to lowercase unaccented text."""
    nfkd = unicodedata.normalize("NFKD", text.lower())
    return "".join(c for c in nfkd if not unicodedata.combining(c)).replace("đ", "d")


def _node_matches_query(
    name: str,
    code: str,
    level: int,
    has_children: bool,
    item_type: str,
    action: str,
    raw_query: str,
) -> bool:
    """Evaluate whether a BOM node matches the multi-criteria search query."""
    q = raw_query.strip().lower()
    if not q:
        return True

    # Fast-path 1: Exact part code match
    clean_code = code.strip().lower()
    if clean_code and q == clean_code:
        return True

    # 1. Level matching: e.g. "l1", "l2", "level 2", "lvl 2", "cấp 2", "cap 2", "level: 2"
    level_match = LEVEL_REGEX.search(q)
    if level_match:
        req_level = int(level_match.group(1))
        # If the level doesn't match, verify that the query isn't an exact part code or name match
        if level != req_level:
            if q not in clean_code and q not in name.lower():
                return False
        # Remove level pattern from query for subsequent keyword matching
        q = (q[:level_match.start()] + " " + q[level_match.end():]).strip()
        if not q:
            return level == req_level

    # 2. Phantom / Has Children matching
    is_phantom = (
        has_children
        or (item_type.strip().lower() == "phantom")
        or ("phantom" in name.lower())
        or ("phantom" in item_type.lower())
    )
    phantom_keywords = (
        "#phantom",
        "phantom",
        "#cụm ảo",
        "cụm ảo",
        "#cum ao",
        "cum ao",
        "#has_children",
        "has_children",
        "#có con",
        "#co con",
        "có con",
        "co con",
        "#cụm",
        "#cum",
    )
    for kw in phantom_keywords:
        if kw in q:
            if not is_phantom:
                return False
            q = q.replace(kw, " ").strip()
            if not q:
                return True
            break

    # 3. No children matching
    no_child_keywords = (
        "#không con",
        "không con",
        "#khong con",
        "khong con",
        "không có con",
        "khong co con",
        "#leaf",
        "leaf",
    )
    for kw in no_child_keywords:
        if kw in q:
            if has_children:
                return False
            q = q.replace(kw, " ").strip()
            if not q:
                return True
            break

    # 4. Action / Rule status matching
    rule2_keywords = (
        "#cắt con",
        "#cat con",
        "#cắt",
        "#cat",
        "#prune_children",
        "cắt con",
        "cat con",
        "prune_children",
    )
    for kw in rule2_keywords:
        if kw in q:
            if action != "prune_children":
                return False
            q = q.replace(kw, " ").strip()
            if not q:
                return True
            break

    rule1_keywords = (
        "#bỏ cả cụm",
        "#bo ca cum",
        "#bỏ cụm",
        "#bo cum",
        "#prune_node",
        "bỏ cả cụm",
        "bo ca cum",
        "bỏ cụm",
        "bo cum",
        "prune_node",
    )
    for kw in rule1_keywords:
        if kw in q:
            if action != "prune_node":
                return False
            q = q.replace(kw, " ").strip()
            if not q:
                return True
            break

    any_rule_keywords = (
        "#rule",
        "#rules",
        "#quy tắc",
        "#quy tac",
        "#đã chọn",
        "#da chon",
        "đã chọn",
        "da chon",
        "quy tắc",
        "quy tac",
    )
    for kw in any_rule_keywords:
        if kw in q:
            if action not in ("prune_children", "prune_node"):
                return False
            q = q.replace(kw, " ").strip()
            if not q:
                return True
            break

    # 5. Remaining keywords matching against (name, code, item_type)
    name_norm = name.lower()
    code_norm = clean_code
    type_norm = item_type.lower()
    name_no_acc = _normalize_vietnamese(name)
    tokens = q.split()
    for tok in tokens:
        tok_no_acc = _normalize_vietnamese(tok)
        match_tok = (
            (tok in name_norm)
            or (tok in code_norm)
            or (tok in type_norm)
            or (tok_no_acc in name_no_acc)
        )
        if not match_tok:
            return False

    return True


class FastBOMTreeWidget(QTreeWidget):
    """High-performance QTreeWidget supporting on-demand QComboBox creation.

    Avoids allocating thousands of heavyweight QWidget handles upfront, preventing
    catastrophic GUI freeze and sluggishness when rendering thousands of BOM nodes.
    """

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.dialog: Any | None = None
        self.itemClicked.connect(self._on_item_clicked)
        self.itemDoubleClicked.connect(self._on_item_clicked)

    def keyPressEvent(self, event) -> None:
        if event.key() in (Qt.Key.Key_Space, Qt.Key.Key_Return, Qt.Key.Key_Enter):
            curr = self.currentItem()
            if curr:
                combo = self.get_or_create_action_combo(curr, 6)
                combo.showPopup()
                return
        super().keyPressEvent(event)

    def get_or_create_action_combo(self, item: QTreeWidgetItem, col: int = 6) -> QComboBox:
        existing = super().itemWidget(item, col)
        if isinstance(existing, QComboBox):
            return existing

        combo = QComboBox()
        combo.addItem(t("bom_visual.action_none"), "none")
        combo.addItem(t("bom_visual.action_prune_children"), "prune_children")
        combo.addItem(t("bom_visual.action_prune_node"), "prune_node")

        dialog = getattr(self, "dialog", None) or self.window()
        act = "none"
        data = item.data(0, Qt.ItemDataRole.UserRole) or {}
        node_key = data.get("node_key")
        if hasattr(dialog, "node_rule_actions") and node_key:
            act = dialog.node_rule_actions.get(node_key, "none")
        elif hasattr(dialog, "rule_actions"):
            clean_name = (data.get("item_name") or "").strip().upper()
            act = dialog.rule_actions.get(clean_name, "none")

        idx = 0
        if act == "prune_children":
            idx = 1
        elif act == "prune_node":
            idx = 2
        combo.setCurrentIndex(idx)

        if hasattr(dialog, "_on_tree_item_action_changed"):
            combo.currentIndexChanged.connect(
                lambda index, tree_item=item, c=combo: dialog._on_tree_item_action_changed(tree_item, c.itemData(index))
            )

        super().setItemWidget(item, col, combo)
        return combo

    def itemWidget(self, item: QTreeWidgetItem, column: int) -> QWidget | None:
        if column == 6:
            return self.get_or_create_action_combo(item, column)
        return super().itemWidget(item, column)

    def _on_item_clicked(self, item: QTreeWidgetItem, column: int) -> None:
        if column == 6:
            combo = self.get_or_create_action_combo(item, column)
            combo.showPopup()


class BOMVisualRuleBuilderDialog(QDialog):
    """Interactive visual tree dialog for creating BOM pruning rules from a real PLM BOM."""

    rules_saved = pyqtSignal(str, int)  # (model_name, rule_count)

    def __init__(
        self,
        filter_manager: BOMFilterManager | None = None,
        initial_model: str | None = None,
        initial_file: Path | str | None = None,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self.setWindowTitle(t("bom_visual.title"))
        self.setAttribute(Qt.WidgetAttribute.WA_StyledBackground, True)
        self.setAutoFillBackground(True)

        self.filter_manager = filter_manager or get_bom_filter_manager()
        self.current_model: str = initial_model or ""
        self.raw_tree: BOMTree | None = None
        self.file_path: Path | None = Path(initial_file) if initial_file else None

        # Specific branch/node action state: {node_key: 'prune_children' | 'prune_node'}
        self.node_rule_actions: dict[str, str] = {}
        # Detailed configured node data: {node_key: {...}}
        self.configured_nodes: dict[str, dict[str, Any]] = {}
        # Existing model rules from database
        self.existing_model_rules: list[Any] = []
        # Rule action state per item_name (for backward compatibility): {item_name: action}
        self.rule_actions: dict[str, str] = {}
        # Part code mapping: {item_name: part_code}
        self.item_part_codes: dict[str, str | None] = {}

        # Search navigation state
        self._search_matching_items: list[QTreeWidgetItem] = []
        self._search_match_index: int = -1

        # Snapshot & rule-ID binding state (for opening from DB without re-browsing Excel
        # and diff-saving without duplicating or losing Part_name / Full_name match_mode)
        self._loaded_from_snapshot: bool = False
        self._snapshot_meta: dict[str, Any] = {}
        self._existing_rules_by_id: dict[int, Any] = {}
        self._rule_action_by_id: dict[int, str] = {}
        self._node_matched_rule_ids: dict[str, list[int]] = {}
        self._rule_id_to_node_keys: dict[int, list[str]] = {}
        self._initial_node_actions: dict[str, str] = {}
        self._user_modified_node_keys: set[str] = set()

        # Background I/O controllers (parse_file / save_tree_snapshot) and search debounce
        self._load_scan_ctrl = GenerationalScanController(self)
        self._snapshot_save_ctrl = GenerationalScanController(self)
        self._has_wait_cursor: bool = False
        self._is_busy_io: bool = False
        self._debounce_search_async: bool | None = None
        self._search_debounce_timer = QTimer(self)
        self._search_debounce_timer.setSingleShot(True)
        self._search_debounce_timer.setInterval(250)
        self._search_debounce_timer.timeout.connect(self._apply_tree_filters)

        self._init_ui()
        self._apply_theme()
        self._is_compact = apply_smart_dialog_geometry(
            self,
            ideal_w=1120,
            ideal_h=640,
            min_w=780,
            min_h=380,
            max_w_ratio=0.94,
            max_h_ratio=0.86,
            margin_bottom=20,
        )
        get_i18n().subscribe(self.retranslate_ui)

        if self.file_path and self.file_path.exists():
            self._load_file(self.file_path)
        elif self.current_model:
            self._try_load_model_snapshot(self.current_model)

    def showEvent(self, event: Any) -> None:
        super().showEvent(event)
        ensure_window_fits_screen(self, margin_bottom=20)

    def _set_io_busy(self, busy: bool) -> None:
        """Toggle busy state for background file parsing / snapshot saving without unbalanced cursors."""
        self._is_busy_io = busy
        for w_name in ("btn_load_file", "combo_model", "btn_save"):
            w = getattr(self, w_name, None)
            if w is not None:
                try:
                    w.setEnabled(not busy)
                except RuntimeError:
                    pass
        if busy and not self._has_wait_cursor:
            QApplication.setOverrideCursor(Qt.CursorShape.WaitCursor)
            self._has_wait_cursor = True
        elif not busy and self._has_wait_cursor:
            QApplication.restoreOverrideCursor()
            self._has_wait_cursor = False

    def _cleanup_resources(self) -> None:
        if hasattr(self, "_search_debounce_timer"):
            self._search_debounce_timer.stop()
        for ctrl_name in ("_load_scan_ctrl", "_snapshot_save_ctrl"):
            ctrl = getattr(self, ctrl_name, None)
            if ctrl is not None:
                ctrl.dispose()
        if getattr(self, "_has_wait_cursor", False):
            QApplication.restoreOverrideCursor()
            self._has_wait_cursor = False
        self._unsubscribe_i18n()

    def _unsubscribe_i18n(self) -> None:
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

    def _init_ui(self) -> None:
        main_layout = QVBoxLayout(self)
        main_layout.setContentsMargins(10, 10, 10, 10)
        main_layout.setSpacing(8)

        # 1. Header Banner Card
        self.header_frame = QFrame()
        self.header_frame.setObjectName("dialog_header_frame")
        header_layout = QHBoxLayout(self.header_frame)
        header_layout.setContentsMargins(12, 8, 12, 8)
        header_layout.setSpacing(10)

        icon_lbl = QLabel()
        icon_lbl.setPixmap(get_theme_manager().get_styled_icon("layers").pixmap(26, 26))
        header_layout.addWidget(icon_lbl)

        title_vbox = QVBoxLayout()
        title_vbox.setSpacing(2)
        self.title_lbl = QLabel(t("bom_visual.header_title"))
        self.title_lbl.setFont(QFont("Calibri", 12, QFont.Weight.Bold))
        title_vbox.addWidget(self.title_lbl)

        self.sub_lbl = QLabel(t("bom_visual.header_subtitle"))
        self.sub_lbl.setFont(QFont("Calibri", 9))
        title_vbox.addWidget(self.sub_lbl)
        header_layout.addLayout(title_vbox)
        header_layout.addStretch()

        # Model selector in header
        model_box = QHBoxLayout()
        self.model_lbl = QLabel(t("bom_visual.lbl_model"))
        self.model_lbl.setFont(QFont("Calibri", 10, QFont.Weight.Bold))
        model_box.addWidget(self.model_lbl)

        self.combo_model = QComboBox()
        self.combo_model.setEditable(True)
        self.combo_model.setMinimumWidth(180)
        self._populate_models()
        self.combo_model.currentTextChanged.connect(self._on_model_changed)
        model_box.addWidget(self.combo_model)
        header_layout.addLayout(model_box)

        main_layout.addWidget(self.header_frame, 0)

        # 2. Control Toolbar
        self.toolbar_group = QGroupBox(t("bom_visual.group_toolbar"))
        tb_main_vbox = QVBoxLayout(self.toolbar_group)
        tb_main_vbox.setContentsMargins(8, 8, 8, 8)
        tb_main_vbox.setSpacing(6)

        # Row 1: File loading & level navigation
        row1_layout = QHBoxLayout()
        row1_layout.setSpacing(8)

        self.btn_load_file = QPushButton(t("bom_visual.btn_load_file"))
        self.btn_load_file.setFont(QFont("Calibri", 10, QFont.Weight.Bold))
        self.btn_load_file.setStyleSheet(
            "background-color: #2563EB; color: white; padding: 6px 14px; border-radius: 4px;"
        )
        self.btn_load_file.setAutoDefault(False)
        self.btn_load_file.setDefault(False)
        self.btn_load_file.clicked.connect(self._on_browse_file)
        row1_layout.addWidget(self.btn_load_file)

        self.lbl_loaded_file = QLabel(t("bom_visual.lbl_no_file"))
        self.lbl_loaded_file.setFont(QFont("Calibri", 9, QFont.Weight.Medium))
        self.lbl_loaded_file.setStyleSheet("color: #64748B;")
        row1_layout.addWidget(self.lbl_loaded_file)

        row1_layout.addStretch()

        self.btn_expand_l2 = QPushButton(t("bom_visual.btn_expand_l2"))
        self.btn_expand_l2.setToolTip(t("bom_visual.tooltip_expand_l2"))
        self.btn_expand_l2.setAutoDefault(False)
        self.btn_expand_l2.setDefault(False)
        self.btn_expand_l2.clicked.connect(self._expand_to_level_2)
        row1_layout.addWidget(self.btn_expand_l2)

        self.btn_expand_all = QPushButton(t("bom_visual.btn_expand_all"))
        self.btn_expand_all.setAutoDefault(False)
        self.btn_expand_all.setDefault(False)
        self.btn_expand_all.clicked.connect(lambda: self.tree_widget.expandAll())
        row1_layout.addWidget(self.btn_expand_all)

        self.btn_collapse_all = QPushButton(t("bom_visual.btn_collapse_all"))
        self.btn_collapse_all.setAutoDefault(False)
        self.btn_collapse_all.setDefault(False)
        self.btn_collapse_all.clicked.connect(lambda: self.tree_widget.collapseAll())
        row1_layout.addWidget(self.btn_collapse_all)

        tb_main_vbox.addLayout(row1_layout)

        # Row 2: Audit Review Toggle + Search Bar + Search Navigation
        row2_layout = QHBoxLayout()
        row2_layout.setSpacing(8)

        self.chk_review_rules = QCheckBox(t("bom_visual.chk_review_rules_init"))
        self.chk_review_rules.setFont(QFont("Calibri", 9, QFont.Weight.Bold))
        self.chk_review_rules.setStyleSheet("color: #D97706; font-weight: bold;")
        self.chk_review_rules.setToolTip(t("bom_visual.tooltip_review_rules"))
        self.chk_review_rules.toggled.connect(self._on_review_mode_toggled)
        row2_layout.addWidget(self.chk_review_rules)

        self.combo_rule_filter = QComboBox()
        self.combo_rule_filter.addItem(t("bom_visual.filter_all"), "all")
        self.combo_rule_filter.addItem(t("bom_visual.filter_prune_children"), "prune_children")
        self.combo_rule_filter.addItem(t("bom_visual.filter_prune_node"), "prune_node")
        self.combo_rule_filter.setEnabled(False)
        self.combo_rule_filter.setToolTip(t("bom_visual.tooltip_rule_filter"))
        self.combo_rule_filter.currentIndexChanged.connect(lambda: self._apply_tree_filters())
        row2_layout.addWidget(self.combo_rule_filter)

        row2_layout.addSpacing(6)

        self.txt_search = QLineEdit()
        self.txt_search.setPlaceholderText(t("bom_visual.placeholder_search"))
        self.txt_search.setMinimumWidth(320)
        self.txt_search.textChanged.connect(self._on_search_text_changed)
        self.txt_search.returnPressed.connect(self._on_search_next)
        self.txt_search.installEventFilter(self)
        row2_layout.addWidget(self.txt_search, 1)

        self.btn_search_prev = QPushButton("◀")
        self.btn_search_prev.setFixedWidth(30)
        self.btn_search_prev.setToolTip(t("bom_visual.tooltip_search_prev"))
        self.btn_search_prev.setAutoDefault(False)
        self.btn_search_prev.setDefault(False)
        self.btn_search_prev.clicked.connect(self._on_search_prev)
        row2_layout.addWidget(self.btn_search_prev)

        self.btn_search_next = QPushButton("▶")
        self.btn_search_next.setFixedWidth(30)
        self.btn_search_next.setToolTip(t("bom_visual.tooltip_search_next"))
        self.btn_search_next.setAutoDefault(False)
        self.btn_search_next.setDefault(False)
        self.btn_search_next.clicked.connect(self._on_search_next)
        row2_layout.addWidget(self.btn_search_next)

        self.btn_search_clear = QPushButton("✖")
        self.btn_search_clear.setFixedWidth(30)
        self.btn_search_clear.setToolTip(t("bom_visual.tooltip_search_clear"))
        self.btn_search_clear.setAutoDefault(False)
        self.btn_search_clear.setDefault(False)
        self.btn_search_clear.clicked.connect(lambda: self.txt_search.clear())
        row2_layout.addWidget(self.btn_search_clear)

        self.lbl_search_status = QLabel("")
        self.lbl_search_status.setFont(QFont("Calibri", 9, QFont.Weight.Bold))
        self.lbl_search_status.setStyleSheet("color: #0284C7;")
        row2_layout.addWidget(self.lbl_search_status)

        tb_main_vbox.addLayout(row2_layout)
        main_layout.addWidget(self.toolbar_group, 0)

        # 3. Main Tab Container: Tab 0 = Interactive BOM Tree, Tab 1 = Unmatched DB Rules
        self.main_tabs = QTabWidget()

        self.tree_group = QGroupBox(t("bom_visual.group_tree"))
        tree_layout = QVBoxLayout(self.tree_group)
        tree_layout.setContentsMargins(8, 8, 8, 8)
        tree_layout.setSpacing(6)

        self.tree_widget = FastBOMTreeWidget(self)
        self.tree_widget.dialog = self
        self.tree_widget.setColumnCount(7)
        self.tree_widget.setHeaderLabels([
            t("bom_visual.col_name"),
            t("bom_visual.col_level"),
            t("bom_visual.col_item_id"),
            t("bom_visual.col_rev"),
            t("bom_visual.col_qty"),
            t("bom_visual.col_has_children"),
            t("bom_visual.col_rule"),
        ])
        setup_interactive_table(
            self.tree_widget,
            default_widths={0: 280, 1: 75, 2: 125, 3: 65, 4: 75, 5: 105, 6: 220},
            min_widths={0: 180, 1: 60, 2: 95, 3: 55, 4: 60, 5: 80, 6: 140},
            stretch_cols=[0, 6],
        )
        self.tree_widget.setAlternatingRowColors(True)
        self.tree_widget.setSelectionMode(QAbstractItemView.SelectionMode.SingleSelection)

        tree_layout.addWidget(self.tree_widget)
        self.main_tabs.addTab(self.tree_group, t("bom_visual.tab_tree"))

        # Tab 1: DB Rules Not Matching Current BOM Tree
        self.unmatched_group = QGroupBox(t("bom_visual.group_unmatched"))
        unmatched_layout = QVBoxLayout(self.unmatched_group)
        unmatched_layout.setContentsMargins(8, 8, 8, 8)
        unmatched_layout.setSpacing(6)

        unmatched_bar = QHBoxLayout()
        unmatched_bar.setSpacing(8)
        self.lbl_unmatched_summary = QLabel(t("bom_visual.unmatched_summary_no_tree", total=0))
        self.lbl_unmatched_summary.setFont(QFont("Calibri", 9, QFont.Weight.Bold))
        unmatched_bar.addWidget(self.lbl_unmatched_summary, 1)

        self.txt_unmatched_search = QLineEdit()
        self.txt_unmatched_search.setPlaceholderText(t("bom_visual.placeholder_unmatched_search"))
        self.txt_unmatched_search.setClearButtonEnabled(True)
        self.txt_unmatched_search.setMaximumWidth(280)
        self.txt_unmatched_search.textChanged.connect(self._filter_unmatched_table)
        unmatched_bar.addWidget(self.txt_unmatched_search)
        unmatched_layout.addLayout(unmatched_bar)

        self.unmatched_rules_table = QTableWidget(0, 6)
        self.unmatched_rules_table.setHorizontalHeaderLabels([
            t("bom_visual.ucol_id"),
            t("bom_visual.ucol_item_name"),
            t("bom_visual.ucol_match_mode"),
            t("bom_visual.ucol_part_code"),
            t("bom_visual.ucol_notes"),
            t("bom_visual.ucol_action"),
        ])
        setup_interactive_table(
            self.unmatched_rules_table,
            default_widths={0: 60, 1: 250, 2: 120, 3: 130, 4: 260, 5: 90},
            min_widths={0: 50, 1: 140, 2: 90, 3: 90, 4: 150, 5: 80},
            stretch_cols=[1, 4],
        )
        self.unmatched_rules_table.setAlternatingRowColors(True)
        self.unmatched_rules_table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.unmatched_rules_table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.unmatched_rules_table.verticalHeader().setDefaultSectionSize(30)
        unmatched_layout.addWidget(self.unmatched_rules_table, 1)

        self.main_tabs.addTab(self.unmatched_group, t("bom_visual.tab_unmatched", count=0))
        main_layout.addWidget(self.main_tabs, 1)

        # 4. Simulation Stats & Action Bar Card
        self.bottom_frame = QFrame()
        self.bottom_frame.setObjectName("dialog_bottom_frame")
        bottom_box = QHBoxLayout(self.bottom_frame)
        bottom_box.setContentsMargins(10, 6, 10, 6)
        bottom_box.setSpacing(10)

        # Stats KPIs
        self.lbl_stats_total = QLabel(t("bom_visual.stats_total", count=0))
        self.lbl_stats_total.setFont(QFont("Calibri", 10, QFont.Weight.Bold))
        bottom_box.addWidget(self.lbl_stats_total)

        self.lbl_stats_filtered = QLabel(t("bom_visual.stats_filtered_init"))
        self.lbl_stats_filtered.setFont(QFont("Calibri", 10, QFont.Weight.Bold))
        self.lbl_stats_filtered.setStyleSheet("color: #059669;")
        bottom_box.addWidget(self.lbl_stats_filtered)

        self.lbl_stats_rules = QLabel(t("bom_visual.stats_rules_init"))
        self.lbl_stats_rules.setFont(QFont("Calibri", 10, QFont.Weight.Bold))
        self.lbl_stats_rules.setStyleSheet("color: #D97706;")
        bottom_box.addWidget(self.lbl_stats_rules)

        bottom_box.addSpacing(15)

        # Preview checkboxes
        self.chk_preview = QCheckBox(t("bom_visual.chk_preview"))
        self.chk_preview.setChecked(True)
        self.chk_preview.toggled.connect(self._apply_simulation_preview)
        bottom_box.addWidget(self.chk_preview)

        self.chk_hide_pruned = QCheckBox(t("bom_visual.chk_hide_pruned"))
        self.chk_hide_pruned.setChecked(False)
        self.chk_hide_pruned.toggled.connect(self._apply_simulation_preview)
        bottom_box.addWidget(self.chk_hide_pruned)

        bottom_box.addStretch()

        self.btn_save = QPushButton(t("bom_visual.btn_save_default"))
        self.btn_save.setFont(QFont("Calibri", 10, QFont.Weight.Bold))
        self.btn_save.setToolTip(t("bom_visual.tooltip_save"))
        self.btn_save.setStyleSheet(
            "background-color: #059669; color: white; padding: 7px 18px; border-radius: 4px;"
        )
        self.btn_save.setAutoDefault(False)
        self.btn_save.setDefault(False)
        self.btn_save.clicked.connect(self._on_save_rules)
        bottom_box.addWidget(self.btn_save)

        self.btn_close = QPushButton(t("common.close"))
        self.btn_close.setFont(QFont("Calibri", 9, QFont.Weight.Bold))
        self.btn_close.setStyleSheet("padding: 7px 14px; border-radius: 4px;")
        self.btn_close.setAutoDefault(False)
        self.btn_close.setDefault(False)
        self.btn_close.clicked.connect(self.reject)
        bottom_box.addWidget(self.btn_close)

        main_layout.addWidget(self.bottom_frame, 0)

        # Prevent all QPushButtons from being triggered automatically on Enter key
        for btn in self.findChildren(QPushButton):
            btn.setAutoDefault(False)
            btn.setDefault(False)

    def retranslate_ui(self, _lang: str | None = None) -> None:
        self.setWindowTitle(t("bom_visual.title"))
        self.title_lbl.setText(t("bom_visual.header_title"))
        self.sub_lbl.setText(t("bom_visual.header_subtitle"))
        self.model_lbl.setText(t("bom_visual.lbl_model"))
        self.toolbar_group.setTitle(t("bom_visual.group_toolbar"))
        self.btn_load_file.setText(t("bom_visual.btn_load_file"))
        if self._loaded_from_snapshot and self.raw_tree is not None:
            src_disp = self._snapshot_meta.get("snapshot_source_filename") or (
                self.file_path.name if self.file_path else "DB"
            )
            upd_disp = self._snapshot_meta.get("snapshot_updated_at") or "-"
            self.lbl_loaded_file.setText(
                t("bom_visual.lbl_loaded_snapshot", source=src_disp, updated=upd_disp)
            )
        elif not self.file_path:
            if self.current_model:
                self.lbl_loaded_file.setText(
                    t("bom_visual.lbl_no_snapshot_hint", model=self.current_model)
                )
            else:
                self.lbl_loaded_file.setText(t("bom_visual.lbl_no_file"))
        self.btn_expand_l2.setText(t("bom_visual.btn_expand_l2"))
        self.btn_expand_l2.setToolTip(t("bom_visual.tooltip_expand_l2"))
        self.btn_expand_all.setText(t("bom_visual.btn_expand_all"))
        self.btn_collapse_all.setText(t("bom_visual.btn_collapse_all"))
        self._update_review_mode_ui()
        self.chk_review_rules.setToolTip(t("bom_visual.tooltip_review_rules"))
        if self.combo_rule_filter.count() >= 3:
            self.combo_rule_filter.setItemText(0, t("bom_visual.filter_all"))
            self.combo_rule_filter.setItemText(1, t("bom_visual.filter_prune_children"))
            self.combo_rule_filter.setItemText(2, t("bom_visual.filter_prune_node"))
        self.combo_rule_filter.setToolTip(t("bom_visual.tooltip_rule_filter"))
        self.txt_search.setPlaceholderText(t("bom_visual.placeholder_search"))
        self.btn_search_prev.setToolTip(t("bom_visual.tooltip_search_prev"))
        self.btn_search_next.setToolTip(t("bom_visual.tooltip_search_next"))
        self.btn_search_clear.setToolTip(t("bom_visual.tooltip_search_clear"))
        self.main_tabs.setTabText(0, t("bom_visual.tab_tree"))
        self.tree_group.setTitle(t("bom_visual.group_tree"))
        self.unmatched_group.setTitle(t("bom_visual.group_unmatched"))
        self.txt_unmatched_search.setPlaceholderText(t("bom_visual.placeholder_unmatched_search"))
        self.unmatched_rules_table.setHorizontalHeaderLabels([
            t("bom_visual.ucol_id"),
            t("bom_visual.ucol_item_name"),
            t("bom_visual.ucol_match_mode"),
            t("bom_visual.ucol_part_code"),
            t("bom_visual.ucol_notes"),
            t("bom_visual.ucol_action"),
        ])
        self.tree_widget.setHeaderLabels([
            t("bom_visual.col_name"),
            t("bom_visual.col_level"),
            t("bom_visual.col_item_id"),
            t("bom_visual.col_rev"),
            t("bom_visual.col_qty"),
            t("bom_visual.col_has_children"),
            t("bom_visual.col_rule"),
        ])
        self.chk_preview.setText(t("bom_visual.chk_preview"))
        self.chk_hide_pruned.setText(t("bom_visual.chk_hide_pruned"))
        if self.current_model:
            self.btn_save.setText(
                t("bom_visual.btn_save_for_model", model=self.current_model)
            )
        else:
            self.btn_save.setText(t("bom_visual.btn_save_default"))
        self.btn_save.setToolTip(t("bom_visual.tooltip_save"))
        self.btn_close.setText(t("common.close"))
        if self.raw_tree is not None:
            self._build_tree_widget()
            self._expand_to_level_2()
            self._apply_simulation_preview()
            self._apply_tree_filters()
        else:
            self.lbl_stats_total.setText(t("bom_visual.stats_total", count=0))
            self.lbl_stats_filtered.setText(t("bom_visual.stats_filtered_init"))
            self.lbl_stats_rules.setText(t("bom_visual.stats_rules_init"))
        self._refresh_unmatched_rules_tab()

    def eventFilter(self, watched: Any, event: Any) -> bool:
        """Filter events on search bar to handle Enter / Shift+Enter navigation."""
        if watched == self.txt_search and event.type() == QKeyEvent.Type.KeyPress:
            if event.key() in (Qt.Key.Key_Return, Qt.Key.Key_Enter):
                if event.modifiers() & Qt.KeyboardModifier.ShiftModifier:
                    self._on_search_prev()
                else:
                    self._on_search_next()
                return True
            elif event.key() == Qt.Key.Key_Escape:
                if self.txt_search.text():
                    self.txt_search.clear()
                    return True
        return super().eventFilter(watched, event)

    def keyPressEvent(self, event: QKeyEvent) -> None:
        """Handle dialog-level key press events to avoid unwanted default button triggers."""
        if event.key() in (Qt.Key.Key_Return, Qt.Key.Key_Enter):
            focus = self.focusWidget()
            if focus == self.txt_search or self.txt_search.hasFocus():
                if event.modifiers() & Qt.KeyboardModifier.ShiftModifier:
                    self._on_search_prev()
                else:
                    self._on_search_next()
                event.accept()
                return
            if isinstance(focus, QPushButton):
                focus.click()
                event.accept()
                return
            if isinstance(focus, QCheckBox):
                focus.toggle()
                event.accept()
                return
            # Prevent default QDialog accept() on Enter
            event.accept()
            return
        elif event.key() == Qt.Key.Key_Escape:
            if self.txt_search.text():
                self.txt_search.clear()
                event.accept()
                return
        super().keyPressEvent(event)

    def _apply_theme(self) -> None:
        """Apply dark/light styling consistent with Kyocera enterprise theme."""
        is_dark = get_theme_manager().is_dark()

        palette = self.palette()
        bg_col = QColor("#0B0F17" if is_dark else "#F8FAFC")
        fg_col = QColor("#F1F5F9" if is_dark else "#0F172A")
        palette.setColor(self.backgroundRole(), bg_col)
        palette.setColor(self.foregroundRole(), fg_col)
        self.setPalette(palette)

        if is_dark:
            self.title_lbl.setStyleSheet("color: #F1F5F9;")
            self.sub_lbl.setStyleSheet("color: #94A3B8;")
            self.model_lbl.setStyleSheet("color: #F1F5F9;")
            self.setStyleSheet(
                """
                BOMVisualRuleBuilderDialog, QDialog { background-color: #0B0F17; color: #F1F5F9; }
                QFrame#dialog_header_frame {
                    background-color: #151D2A;
                    border: 1px solid #2A374A;
                    border-radius: 6px;
                }
                QFrame#dialog_bottom_frame {
                    background-color: #151D2A;
                    border: 1px solid #2A374A;
                    border-radius: 6px;
                }
                QGroupBox {
                    font-weight: bold;
                    border: 1px solid #2A374A;
                    border-radius: 6px;
                    margin-top: 6px;
                    padding-top: 10px;
                    color: #E2E8F0;
                    background-color: #111722;
                }
                QGroupBox::title {
                    subcontrol-origin: margin;
                    left: 8px;
                    padding: 0 4px;
                    color: #38BDF8;
                }
                QLineEdit, QComboBox {
                    background-color: #151D2A;
                    color: #F1F5F9;
                    border: 1px solid #2A374A;
                    border-radius: 4px;
                    padding: 4px 8px;
                }
                QLineEdit:focus, QComboBox:focus {
                    border: 1px solid #3B82F6;
                }
                QTreeWidget {
                    background-color: #151D2A;
                    alternate-background-color: #1A2436;
                    color: #F1F5F9;
                    border: 1px solid #2A374A;
                    border-radius: 4px;
                }
                QTreeWidget::item {
                    color: #F1F5F9;
                    padding: 3px 0px;
                }
                QTreeWidget::item:selected {
                    background-color: #1E3A5F;
                    color: #FFFFFF;
                    font-weight: bold;
                }
                QTreeWidget::item:hover {
                    background-color: #1E293B;
                }
                QHeaderView::section {
                    background-color: #1A2436;
                    color: #94A3B8;
                    font-weight: 600;
                    border: 1px solid #2A374A;
                    padding: 4px 6px;
                }
                QPushButton {
                    background-color: #1E293B;
                    color: #F1F5F9;
                    border: 1px solid #334155;
                    border-radius: 4px;
                    padding: 5px 10px;
                }
                QPushButton:hover {
                    background-color: #293548;
                    border-color: #475569;
                }
                QCheckBox {
                    color: #F1F5F9;
                }
                QTabWidget::pane {
                    border: 1px solid #2A374A;
                    background-color: #111722;
                    border-radius: 6px;
                }
                QTabBar::tab {
                    background-color: #151D2A;
                    color: #94A3B8;
                    border: 1px solid #2A374A;
                    padding: 6px 14px;
                    margin-right: 4px;
                    border-top-left-radius: 5px;
                    border-top-right-radius: 5px;
                    font-weight: bold;
                }
                QTabBar::tab:selected {
                    background-color: #1E3A5F;
                    color: #FFFFFF;
                    border-bottom-color: #111722;
                }
                QTableWidget {
                    background-color: #151D2A;
                    alternate-background-color: #1A2436;
                    color: #F1F5F9;
                    border: 1px solid #2A374A;
                    gridline-color: #2A374A;
                }
                QTableWidget::item:selected {
                    background-color: #1E3A5F;
                    color: #FFFFFF;
                }
                """
            )
        else:
            self.title_lbl.setStyleSheet("color: #0F172A;")
            self.sub_lbl.setStyleSheet("color: #64748B;")
            self.model_lbl.setStyleSheet("color: #0F172A;")
            self.setStyleSheet(
                """
                BOMVisualRuleBuilderDialog, QDialog { background-color: #F8FAFC; color: #0F172A; }
                QFrame#dialog_header_frame {
                    background-color: #F1F5F9;
                    border: 1px solid #CBD5E1;
                    border-radius: 6px;
                }
                QFrame#dialog_bottom_frame {
                    background-color: #F1F5F9;
                    border: 1px solid #CBD5E1;
                    border-radius: 6px;
                }
                QGroupBox {
                    font-weight: bold;
                    border: 1px solid #CBD5E1;
                    border-radius: 6px;
                    margin-top: 6px;
                    padding-top: 10px;
                    color: #1E293B;
                    background-color: #FFFFFF;
                }
                QGroupBox::title {
                    subcontrol-origin: margin;
                    left: 8px;
                    padding: 0 4px;
                    color: #0284C7;
                }
                QLineEdit, QComboBox {
                    background-color: #FFFFFF;
                    color: #0F172A;
                    border: 1px solid #CBD5E1;
                    border-radius: 4px;
                    padding: 4px 8px;
                }
                QLineEdit:focus, QComboBox:focus {
                    border: 1px solid #2563EB;
                }
                QTreeWidget {
                    background-color: #FFFFFF;
                    alternate-background-color: #F8FAFC;
                    color: #0F172A;
                    border: 1px solid #CBD5E1;
                    border-radius: 4px;
                }
                QTreeWidget::item {
                    color: #0F172A;
                    padding: 3px 0px;
                }
                QTreeWidget::item:selected {
                    background-color: #DBEAFE;
                    color: #1E40AF;
                    font-weight: bold;
                }
                QTreeWidget::item:hover {
                    background-color: #F1F5F9;
                }
                QHeaderView::section {
                    background-color: #F1F5F9;
                    color: #475569;
                    font-weight: 600;
                    border: 1px solid #CBD5E1;
                    padding: 4px 6px;
                }
                QPushButton {
                    background-color: #F1F5F9;
                    color: #0F172A;
                    border: 1px solid #CBD5E1;
                    border-radius: 4px;
                    padding: 5px 10px;
                }
                QPushButton:hover {
                    background-color: #E2E8F0;
                    border-color: #94A3B8;
                }
                QCheckBox {
                    color: #0F172A;
                }
                QTabWidget::pane {
                    border: 1px solid #CBD5E1;
                    background-color: #FFFFFF;
                    border-radius: 6px;
                }
                QTabBar::tab {
                    background-color: #F1F5F9;
                    color: #475569;
                    border: 1px solid #CBD5E1;
                    padding: 6px 14px;
                    margin-right: 4px;
                    border-top-left-radius: 5px;
                    border-top-right-radius: 5px;
                    font-weight: bold;
                }
                QTabBar::tab:selected {
                    background-color: #FFFFFF;
                    color: #0F172A;
                    border-bottom-color: #FFFFFF;
                }
                QTableWidget {
                    background-color: #FFFFFF;
                    alternate-background-color: #F8FAFC;
                    color: #0F172A;
                    border: 1px solid #CBD5E1;
                    gridline-color: #CBD5E1;
                }
                QTableWidget::item:selected {
                    background-color: #DBEAFE;
                    color: #1E40AF;
                }
                """
            )

    def _populate_models(self) -> None:
        """Populate model combobox from database and dictionary service."""
        models = self.filter_manager.get_all_models()
        try:
            known = get_machine_dict_service().get_model_names()
        except Exception:
            known = []
        all_models = sorted(list(set(models + known)), key=lambda s: s.lower())

        self.combo_model.clear()
        self.combo_model.addItems(all_models)
        if self.current_model:
            idx = self.combo_model.findText(self.current_model, Qt.MatchFlag.MatchFixedString)
            if idx >= 0:
                self.combo_model.setCurrentIndex(idx)
            else:
                self.combo_model.setEditText(self.current_model)

    def _on_model_changed(self, model_name: str) -> None:
        self.current_model = model_name.strip()
        self.btn_save.setText(
            t("bom_visual.btn_save_for_model", model=self.current_model or t("bom_filter.model_not_selected"))
        )
        if self.raw_tree is None or self._loaded_from_snapshot:
            loaded = self._try_load_model_snapshot(self.current_model) if self.current_model else False
            if not loaded and self._loaded_from_snapshot:
                self.raw_tree = None
                self.file_path = None
                self._loaded_from_snapshot = False
                self._snapshot_meta = {}
                self.tree_widget.clear()
                self.lbl_stats_total.setText(t("bom_visual.stats_total", count=0))
                self.lbl_stats_filtered.setText(t("bom_visual.stats_filtered_init"))
                self.lbl_stats_rules.setText(t("bom_visual.stats_rules_init"))
                self._load_existing_model_rules()
                self._refresh_unmatched_rules_tab()
        else:
            self._load_existing_model_rules()
            self._build_tree_widget()
            self._expand_to_level_2()
            self._update_review_mode_ui()
            self._apply_simulation_preview()
            self._apply_tree_filters()

    def _try_load_model_snapshot(self, model_name: str) -> bool:
        """Auto-load saved BOM tree snapshot from DB for model_name when no Excel file was loaded."""
        clean_model = (model_name or "").strip()
        if not clean_model:
            return False

        snap_tree = self.filter_manager.get_tree_snapshot(clean_model)
        if snap_tree is None or not snap_tree.roots:
            self._loaded_from_snapshot = False
            self._snapshot_meta = {}
            if self.raw_tree is None:
                self.lbl_loaded_file.setStyleSheet("color: #D97706;")
                self.lbl_loaded_file.setText(
                    t("bom_visual.lbl_no_snapshot_hint", model=clean_model)
                )
                self.lbl_loaded_file.setToolTip("")
                self._load_existing_model_rules()
                self._refresh_unmatched_rules_tab()
            return False

        self.raw_tree = snap_tree
        self.file_path = Path(snap_tree.source_file) if snap_tree.source_file else None
        self._loaded_from_snapshot = True
        self._snapshot_meta = dict(snap_tree.metadata or {})

        src_disp = self._snapshot_meta.get("snapshot_source_filename") or (
            self.file_path.name if self.file_path else "DB"
        )
        upd_disp = self._snapshot_meta.get("snapshot_updated_at") or "-"
        self.lbl_loaded_file.setStyleSheet("color: #059669;")
        self.lbl_loaded_file.setText(
            t("bom_visual.lbl_loaded_snapshot", source=src_disp, updated=upd_disp)
        )
        self.lbl_loaded_file.setToolTip(
            t(
                "bom_visual.tooltip_loaded_snapshot",
                source=src_disp,
                count=snap_tree.size(),
                updated=upd_disp,
            )
        )

        self._load_existing_model_rules()
        self._build_tree_widget()
        self._expand_to_level_2()
        self._update_review_mode_ui()
        self._apply_simulation_preview()
        self._apply_tree_filters()
        return True

    def _on_browse_file(self) -> None:
        """Open file dialog to choose PLM BOM file."""
        fpath, _ = QFileDialog.getOpenFileName(
            self,
            t("bom_visual.browse_dialog_title"),
            safe_dialog_start_dir(self.file_path.parent if self.file_path else "", fallback=get_app_base_dir()),
            t("common.file_filter_excel_xls"),
        )
        if not fpath:
            return

        self._load_file(Path(fpath))

    def _dispatch_save_tree_snapshot(
        self,
        model_name: str,
        tree_obj: BOMTree,
        source_filename: str,
        *,
        async_save: bool | None = None,
        on_done: Any = None,
    ) -> None:
        """Persist BOM tree snapshot off the UI thread when running asynchronously."""
        def _worker() -> None:
            self.filter_manager.save_tree_snapshot(
                model_name,
                tree_obj,
                source_filename=source_filename,
            )

        if should_run_async(async_save):
            def _ok(_res: Any) -> None:
                if on_done is not None:
                    on_done()

            def _err(err_msg: str) -> None:
                logger.warning("Failed to save BOM tree snapshot for %s: %s", model_name, err_msg)
                if on_done is not None:
                    on_done()

            self._snapshot_save_ctrl.submit(_worker, on_result=_ok, on_error=_err)
            return

        self._snapshot_save_ctrl.next_generation()
        try:
            _worker()
        except Exception as snap_ex:
            logger.warning("Failed to save BOM tree snapshot for %s: %s", model_name, snap_ex)
        if on_done is not None:
            on_done()

    def _apply_loaded_tree(
        self,
        file_path: Path,
        parsed_tree: BOMTree,
        *,
        async_snapshot: bool | None = None,
    ) -> None:
        """Apply parsed BOM tree onto the QTreeWidget on the UI thread."""
        try:
            self.raw_tree = parsed_tree
            self.file_path = file_path
            self._loaded_from_snapshot = False
            self._snapshot_meta = {}

            # Check if BOM has part names
            all_nodes = self.raw_tree.get_all_nodes() if hasattr(self.raw_tree, "get_all_nodes") else []
            has_names = any(
                bool(n.item_name and n.item_name.strip().upper() != (n.item_id or "").strip().upper())
                for n in all_nodes
            )
            if not has_names and all_nodes:
                self.lbl_loaded_file.setStyleSheet("color: #0284C7;")
                self.lbl_loaded_file.setText(t("bom_visual.lbl_loaded_missing_text", name=file_path.name))
                self.lbl_loaded_file.setToolTip(
                    t("bom_visual.tooltip_loaded_missing_text", path=file_path)
                )
            else:
                self.lbl_loaded_file.setStyleSheet("color: #64748B;")
                self.lbl_loaded_file.setText(f"📁 {file_path.name}")
                self.lbl_loaded_file.setToolTip(str(file_path))

            # Auto-detect model if empty (blockSignals so _on_model_changed doesn't overwrite raw_tree)
            if not self.current_model:
                fname = file_path.name.upper()
                for m in self.filter_manager.get_all_models():
                    if m.upper() in fname:
                        self.combo_model.blockSignals(True)
                        self.combo_model.setCurrentText(m)
                        self.combo_model.blockSignals(False)
                        self.current_model = m
                        self.btn_save.setText(
                            t("bom_visual.btn_save_for_model", model=self.current_model)
                        )
                        break

            # Save tree snapshot for this model into shared DB (background QThreadPool in GUI)
            if self.current_model and self.raw_tree and self.raw_tree.roots:
                self._dispatch_save_tree_snapshot(
                    self.current_model,
                    self.raw_tree,
                    source_filename=file_path.name,
                    async_save=async_snapshot,
                )

            # Pre-load existing rules for this model into action dictionary
            self._load_existing_model_rules()

            self._build_tree_widget()
            self._expand_to_level_2()
            self._update_review_mode_ui()
            self._apply_simulation_preview()
            self._apply_tree_filters()
        finally:
            self._set_io_busy(False)

    def _on_load_file_error(self, file_path: Path, err: Exception | str) -> None:
        """Handle BOM file parse failure on the UI thread."""
        self._set_io_busy(False)
        self.lbl_loaded_file.setText(
            f"📁 {self.file_path.name}" if self.file_path else ""
        )
        logger.error("Error loading BOM tree from %s: %s", file_path, err)
        err_obj = err if isinstance(err, Exception) else RuntimeError(err)
        QMessageBox.critical(
            self,
            t("msg.error.load_bom_title"),
            t("msg.error.load_bom_body", error=sanitize_error_for_user(err_obj)),
        )

    def _load_file(self, file_path: Path, *, async_load: bool | None = None) -> None:
        """Parse BOM file (background QThreadPool in GUI) and populate the tree widget."""
        self._set_io_busy(True)
        self.lbl_loaded_file.setText(t("bom_visual.lbl_loading_file"))

        if should_run_async(async_load):
            def _parse_worker(fp: Path = file_path) -> BOMTree:
                return BOMTreeParser().parse_file(fp)

            self._load_scan_ctrl.submit(
                _parse_worker,
                on_result=lambda tree_obj, fp=file_path: self._apply_loaded_tree(
                    fp, tree_obj, async_snapshot=async_load
                ),
                on_error=lambda err_msg, fp=file_path: self._on_load_file_error(fp, err_msg),
            )
            return

        self._load_scan_ctrl.next_generation()
        try:
            parsed = BOMTreeParser().parse_file(file_path)
        except Exception as ex:
            self._on_load_file_error(file_path, ex)
            return
        self._apply_loaded_tree(file_path, parsed, async_snapshot=async_load)

    def _load_existing_model_rules(self) -> None:
        """Load any existing rules for current model to pre-select them on the tree."""
        self.node_rule_actions.clear()
        self.configured_nodes.clear()
        self.rule_actions.clear()
        self.existing_model_rules = []
        self._existing_rules_by_id = {}
        self._rule_action_by_id = {}
        self._node_matched_rule_ids = {}
        self._rule_id_to_node_keys = {}
        self._initial_node_actions = {}
        self._user_modified_node_keys.clear()
        self._rule_lookup_branch_code: dict[tuple[str, str], list[tuple[str, int | None]]] = {}
        self._rule_lookup_code: dict[str, list[tuple[str, int | None]]] = {}
        self._rule_lookup_code_any_branch: dict[str, list[tuple[str, int | None]]] = {}
        self._rule_lookup_branch_name: dict[tuple[str, str], list[tuple[str, int | None]]] = {}
        self._rule_lookup_name: dict[str, list[tuple[str, int | None]]] = {}
        self._rule_substring_rules: list[tuple[str | None, str, str, int | None]] = []

        if not self.current_model:
            return

        self.existing_model_rules = self.filter_manager.get_rules_for_model(self.current_model)
        for r in self.existing_model_rules:
            r_notes = (r.notes or "").lower()
            act = (
                "prune_node"
                if (
                    "loại bỏ cả cụm" in r_notes
                    or "prune_node" in r_notes
                    or t("bom_visual.note_prune_node").lower() in r_notes
                )
                else "prune_children"
            )
            rid = getattr(r, "id", None)
            if rid is not None:
                self._existing_rules_by_id[rid] = r
                self._rule_action_by_id[rid] = act

            expected_parent = None
            m = re.search(r"\[branch:\s*([^\]]+)\]", r.notes or "")
            if m:
                expected_parent = m.group(1).strip().upper()

            mode = (
                r.match_mode.value
                if hasattr(r.match_mode, "value")
                else str(r.match_mode or "Full_name")
            ).strip().lower()
            has_part_code = bool(r.part_code and r.part_code.strip())

            if has_part_code:
                clean_code = r.part_code.strip().upper()
                if expected_parent:
                    self._rule_lookup_branch_code.setdefault((expected_parent, clean_code), []).append((act, rid))
                    self._rule_lookup_code_any_branch.setdefault(clean_code, []).append((act, rid))
                else:
                    self._rule_lookup_code.setdefault(clean_code, []).append((act, rid))
            elif mode == "part_code" and r.item_name and r.item_name.strip():
                clean_code = r.item_name.strip().upper()
                if expected_parent:
                    self._rule_lookup_branch_code.setdefault((expected_parent, clean_code), []).append((act, rid))
                    self._rule_lookup_code_any_branch.setdefault(clean_code, []).append((act, rid))
                else:
                    self._rule_lookup_code.setdefault(clean_code, []).append((act, rid))

            if r.item_name and r.item_name.strip():
                clean_name = r.item_name.strip().upper()
                if clean_name not in ("RELEASED", "(CHƯA ĐẶT TÊN)"):
                    self.rule_actions[clean_name] = act
                    if r.part_code:
                        self.item_part_codes[clean_name] = r.part_code
                    # Only index by item_name when part_code is NOT specified!
                    # When part_code is present, matching must be strictly by part_code
                    # so same-name phantoms/assemblies with different part codes (e.g. Level 3 vs Level 4)
                    # are never conflated.
                    if not has_part_code and mode != "part_code":
                        if mode == "part_name":
                            self._rule_substring_rules.append((expected_parent, clean_name, act, rid))
                        else:
                            if expected_parent:
                                self._rule_lookup_branch_name.setdefault((expected_parent, clean_name), []).append((act, rid))
                            else:
                                self._rule_lookup_name.setdefault(clean_name, []).append((act, rid))

        self._update_review_mode_ui()

    def _get_min_branch_level(self) -> int:
        """Return minimum parent level that should attach [branch: parent_code].
        In full machine BOMs (either starting at Level 0 or where the single Level 1 root
        is a machine PHANTOM root), Level 1 is the whole-machine Phantom Root, so branch
        constraints only start at Level 2.
        """
        if self.raw_tree and self.raw_tree.roots:
            if any(getattr(r, "level", 0) == 0 for r in self.raw_tree.roots):
                return 2
            if len(self.raw_tree.roots) == 1:
                r0 = self.raw_tree.roots[0]
                r0_name = (getattr(r0, "item_name", "") or "").strip().upper()
                r0_id = (getattr(r0, "item_id", "") or "").strip().upper()
                if r0_name.startswith("PHANTOM") or r0_id.startswith(("TVC", "110", "T10")):
                    return 2
        if self.tree_widget.topLevelItemCount() > 0 and self.tree_widget.topLevelItem(0).text(1) == "L0":
            return 2
        return 1

    def _find_matching_model_rules(
        self,
        node: BOMNode,
        parent_item: QTreeWidgetItem | None = None,
        parent_part_code: str | None = None,
    ) -> tuple[str | None, list[int]]:
        """Check if existing DB rules match this node, returning (primary_action, matched_rule_ids)."""
        if not getattr(self, "existing_model_rules", None):
            return None, []

        if parent_part_code is None and parent_item is not None:
            p_data = parent_item.data(0, Qt.ItemDataRole.UserRole) or {}
            p_level = p_data.get("level", 0)
            min_branch_level = self._get_min_branch_level()
            if p_level >= min_branch_level:
                parent_part_code = p_data.get("item_id")

        node_code = (node.item_id or "").strip().upper()
        node_name = (node.item_name or "").strip().upper()
        p_code = parent_part_code.strip().upper() if parent_part_code else None

        primary_action: str | None = None
        matched_ids: list[int] = []
        seen_ids: set[int] = set()

        def _collect(entries: list[tuple[str, int | None]]) -> None:
            nonlocal primary_action
            for act, rid in entries:
                if primary_action is None:
                    primary_action = act
                if rid is not None and rid not in seen_ids:
                    seen_ids.add(rid)
                    matched_ids.append(rid)

        # 1. Match by part_code with branch
        if p_code and node_code and (p_code, node_code) in getattr(self, "_rule_lookup_branch_code", {}):
            _collect(self._rule_lookup_branch_code[(p_code, node_code)])

        # 2. Match by part_code without branch
        if node_code and node_code in getattr(self, "_rule_lookup_code", {}):
            _collect(self._rule_lookup_code[node_code])

        # 2b. Cross-variant part_code match (when parent unit variant code differs)
        if (
            node_code
            and node_code in getattr(self, "_rule_lookup_code_any_branch", {})
            and p_code != node_code
        ):
            _collect(self._rule_lookup_code_any_branch[node_code])

        # 3. Match by item_name (only for rules without part_code)
        if node_name and node_name not in ("RELEASED", "(CHƯA ĐẶT TÊN)"):
            if p_code and (p_code, node_name) in getattr(self, "_rule_lookup_branch_name", {}):
                _collect(self._rule_lookup_branch_name[(p_code, node_name)])
            if node_name in getattr(self, "_rule_lookup_name", {}):
                _collect(self._rule_lookup_name[node_name])

            # 4. Substring match (part_name mode)
            if getattr(self, "_rule_substring_rules", None):
                sub_hits = [
                    (act, rid)
                    for exp_p, substr, act, rid in self._rule_substring_rules
                    if not (exp_p and p_code != exp_p) and substr in node_name
                ]
                if sub_hits:
                    _collect(sub_hits)

        return primary_action, matched_ids

    def _find_matching_model_rule_action(
        self,
        node: BOMNode,
        parent_item: QTreeWidgetItem | None = None,
        parent_part_code: str | None = None,
    ) -> str | None:
        """Backward-compatible wrapper returning only the primary matching action."""
        action, _ = self._find_matching_model_rules(
            node,
            parent_item=parent_item,
            parent_part_code=parent_part_code,
        )
        return action

    def _build_tree_widget(self) -> None:
        """Construct QTreeWidgetItem nodes recursively from self.raw_tree in high-performance batch mode."""
        self.tree_widget.clear()
        self._node_matched_rule_ids.clear()
        self._rule_id_to_node_keys.clear()
        self._initial_node_actions.clear()
        if not self.raw_tree:
            self._refresh_unmatched_rules_tab()
            return

        self.tree_widget.setUpdatesEnabled(False)
        try:
            top_items: list[QTreeWidgetItem] = []
            for root_node in self.raw_tree.roots:
                top_items.append(self._create_tree_item(root_node, parent_part_code=None, parent_path=""))
            self.tree_widget.addTopLevelItems(top_items)
        finally:
            self.tree_widget.setUpdatesEnabled(True)
        auto_fit_table_columns(self.tree_widget)
        self._refresh_unmatched_rules_tab()

    def _create_tree_item(
        self,
        node: BOMNode,
        parent_part_code: str | None = None,
        parent_path: str = "",
    ) -> QTreeWidgetItem:
        """Create a tree item for node, match rules, set text, and recurse for children."""
        item = QTreeWidgetItem()
        item_name = (node.item_name or "").strip()
        item_id = (node.item_id or "").strip()

        # If item_name exists and is distinct from item_id, use it
        if item_name and item_name.upper() != item_id.upper():
            item_display_name = item_name
        else:
            # Fallback when BOM export lacks 'Parts Text' description in PLM export
            mach_info = (
                self._machine_dict.extract_and_lookup_material(item_id)
                if (node.level == 0 and hasattr(self, "_machine_dict"))
                else None
            )
            if mach_info and mach_info.machine_name:
                item_display_name = t(
                    "bom_visual.fallback_item_with_model",
                    id=item_id,
                    model=mach_info.machine_name,
                )
            elif item_id:
                item_display_name = t("bom_visual.fallback_item_no_name", id=item_id)
            else:
                item_display_name = t("bom_visual.unnamed_item")
            item.setToolTip(
                0,
                t("bom_visual.tooltip_item_no_name", id=item_id or "N/A"),
            )

        item.setText(0, item_display_name)
        item.setText(1, f"L{node.level}")
        item.setText(2, node.item_id or "")
        item.setText(3, getattr(node, "revision", "") or "")
        item.setText(4, str(getattr(node, "quantity", 1)))
        item.setText(5, t("common.yes") if node.has_children else t("common.no"))

        # Alignment
        item.setTextAlignment(1, Qt.AlignmentFlag.AlignCenter)
        item.setTextAlignment(2, Qt.AlignmentFlag.AlignCenter)
        item.setTextAlignment(3, Qt.AlignmentFlag.AlignCenter)
        item.setTextAlignment(4, Qt.AlignmentFlag.AlignCenter)
        item.setTextAlignment(5, Qt.AlignmentFlag.AlignCenter)

        # Ensure nodes at level <= 1 (or level 0 in partial BOM) never have parent_part_code assigned
        min_branch_level = self._get_min_branch_level()
        if node.level < min_branch_level:
            parent_part_code = None

        # Unique branch/node identifier
        node_key = f"{parent_path}/{node.item_id}_r{node.row_index or id(node)}"
        current_path = f"{parent_path}/{node.item_id}" if parent_path else (node.item_id or "")

        # Always evaluate DB rules matching this node to bind rule.id(s) for diff save & Tab 2
        db_action, matched_ids = self._find_matching_model_rules(node, parent_part_code=parent_part_code)
        if matched_ids:
            self._node_matched_rule_ids[node_key] = list(matched_ids)
            for rid in matched_ids:
                self._rule_id_to_node_keys.setdefault(rid, []).append(node_key)
        if db_action:
            self._initial_node_actions[node_key] = db_action

        # Store domain data
        item.setData(0, Qt.ItemDataRole.UserRole, {
            "node_key": node_key,
            "level": node.level,
            "item_name": node.item_name or node.item_id or "",
            "item_id": node.item_id,
            "has_children": node.has_children,
            "item_type": getattr(node, "item_type", "") or "",
            "row_index": node.row_index,
            "parent_part_code": parent_part_code,
            "parent_path": parent_path,
            "matched_rule_ids": list(matched_ids),
        })

        # Record part code
        if node.item_name:
            clean_name = node.item_name.strip().upper()
            if clean_name not in self.item_part_codes or not self.item_part_codes[clean_name]:
                self.item_part_codes[clean_name] = node.item_id
        elif node.item_id:
            clean_id = node.item_id.strip().upper()
            if clean_id not in self.item_part_codes or not self.item_part_codes[clean_id]:
                self.item_part_codes[clean_id] = node.item_id

        # Check existing / modified action
        if node_key in self._user_modified_node_keys:
            current_action = self.node_rule_actions.get(node_key)
            if current_action and node_key in self.configured_nodes:
                self.configured_nodes[node_key]["tree_item"] = item
                self.configured_nodes[node_key]["matched_rule_ids"] = list(matched_ids)
        else:
            current_action = self.node_rule_actions.get(node_key)
            if not current_action:
                current_action = db_action
                if current_action:
                    self.node_rule_actions[node_key] = current_action
                    self.configured_nodes[node_key] = {
                        "action": current_action,
                        "item_name": node.item_name or "",
                        "part_code": node.item_id,
                        "level": node.level,
                        "parent_part_code": parent_part_code,
                        "matched_rule_ids": list(matched_ids),
                        "tree_item": item,
                    }
                    if node.item_name:
                        clean_name = node.item_name.strip().upper()
                        self.rule_actions[clean_name] = current_action
                        self.item_part_codes[clean_name] = node.item_id
            elif node_key in self.configured_nodes:
                self.configured_nodes[node_key]["tree_item"] = item
                self.configured_nodes[node_key]["matched_rule_ids"] = list(matched_ids)

        if matched_ids:
            parts_info = []
            for rid in matched_ids:
                r_obj = self._existing_rules_by_id.get(rid)
                mm = r_obj.match_mode if r_obj else "Full_name"
                parts_info.append(f"#{rid} ({mm})")
            item.setToolTip(6, t("bom_visual.tooltip_matched_rule", info=", ".join(parts_info)))

        # Display filter action text in column 6
        act_text = ACTION_DISPLAY_TEXT.get(current_action or "none", ACTION_DISPLAY_TEXT["none"])
        item.setText(6, act_text)
        item.setTextAlignment(6, Qt.AlignmentFlag.AlignCenter)

        # Recurse for children
        # In a full BOM hierarchy (starts at Level 0), Level 1 is the Phantom Root
        # which varies across model variants, so nodes at level <= 1 do not propagate
        # branch constraints. Only functional modules from Level 2 downwards (or root
        # modules if no Level 0 exists in synthetic/partial BOM) pass parent_part_code.
        child_parent_code = node.item_id if node.level >= min_branch_level else None
        for child in node.children:
            child_item = self._create_tree_item(child, parent_part_code=child_parent_code, parent_path=current_path)
            item.addChild(child_item)

        return item

    def _add_node_to_tree(
        self,
        node: BOMNode,
        parent_item: QTreeWidgetItem | None = None,
        parent_path: str = "",
    ) -> QTreeWidgetItem:
        """Create a tree item for node and recurse for children (backward-compatible API)."""
        parent_part_code = None
        if parent_item:
            p_data = parent_item.data(0, Qt.ItemDataRole.UserRole) or {}
            p_level = p_data.get("level", 0)
            min_branch_level = self._get_min_branch_level()
            if p_level >= min_branch_level:
                parent_part_code = p_data.get("item_id")

        item = self._create_tree_item(node, parent_part_code=parent_part_code, parent_path=parent_path)
        if parent_item:
            parent_item.addChild(item)
        else:
            self.tree_widget.addTopLevelItem(item)
        return item

    def _on_tree_item_action_changed(self, item: QTreeWidgetItem, new_action: str) -> None:
        """Update action rule for THIS specific tree node/branch and refresh preview."""
        data = item.data(0, Qt.ItemDataRole.UserRole) or {}
        node_key = data.get("node_key")
        if not node_key:
            return

        item_name = data.get("item_name") or ""
        clean_name = item_name.strip().upper()
        self._user_modified_node_keys.add(node_key)

        if new_action == "none":
            self.node_rule_actions.pop(node_key, None)
            self.configured_nodes.pop(node_key, None)
            still_used = any(
                n.get("item_name", "").strip().upper() == clean_name
                for n in self.configured_nodes.values()
            )
            if not still_used and clean_name:
                self.rule_actions.pop(clean_name, None)
        else:
            self.node_rule_actions[node_key] = new_action
            self.configured_nodes[node_key] = {
                "action": new_action,
                "item_name": item_name,
                "part_code": data.get("item_id"),
                "level": data.get("level"),
                "parent_part_code": data.get("parent_part_code"),
                "matched_rule_ids": list(self._node_matched_rule_ids.get(node_key, [])),
                "tree_item": item,
            }
            if clean_name:
                self.rule_actions[clean_name] = new_action
                self.item_part_codes[clean_name] = data.get("item_id")

        # Update text in column 6
        act_text = ACTION_DISPLAY_TEXT.get(new_action, ACTION_DISPLAY_TEXT["none"])
        item.setText(6, act_text)

        # Update review mode UI count
        self._update_review_mode_ui()

        # Re-run simulation preview & tree filters
        self._apply_simulation_preview()
        self._apply_tree_filters()

    def _on_action_changed(
        self,
        item_name: str | None,
        new_action: str,
        part_code: str | None = None,
    ) -> None:
        """Programmatic helper to set action for nodes matching item_name and/or part_code."""
        if not item_name and not part_code:
            return

        clean_name = (item_name or "").strip().upper()
        clean_code = (part_code or "").strip().upper()
        if clean_name:
            if new_action == "none":
                self.rule_actions.pop(clean_name, None)
            else:
                self.rule_actions[clean_name] = new_action

        target_idx = 0
        if new_action == "prune_children":
            target_idx = 1
        elif new_action == "prune_node":
            target_idx = 2

        act_text = ACTION_DISPLAY_TEXT.get(new_action, ACTION_DISPLAY_TEXT["none"])

        def visit(item: QTreeWidgetItem) -> None:
            data = item.data(0, Qt.ItemDataRole.UserRole) or {}
            n_name = (data.get("item_name") or "").strip().upper()
            n_code = (data.get("item_id") or "").strip().upper()
            is_match = False
            if clean_code and clean_name:
                is_match = (n_code == clean_code and n_name == clean_name) or (n_code == clean_code)
            elif clean_code:
                is_match = n_code == clean_code
            elif clean_name:
                is_match = n_name == clean_name or n_code == clean_name
            if is_match:
                node_key = data.get("node_key")
                if node_key:
                    self._user_modified_node_keys.add(node_key)
                if new_action == "none":
                    self.node_rule_actions.pop(node_key, None)
                    self.configured_nodes.pop(node_key, None)
                else:
                    self.node_rule_actions[node_key] = new_action
                    self.configured_nodes[node_key] = {
                        "action": new_action,
                        "item_name": data.get("item_name") or "",
                        "part_code": data.get("item_id"),
                        "level": data.get("level"),
                        "parent_part_code": data.get("parent_part_code"),
                        "matched_rule_ids": list(self._node_matched_rule_ids.get(node_key, []) if node_key else []),
                        "tree_item": item,
                    }
                    if clean_name:
                        self.item_part_codes[clean_name] = data.get("item_id")
                item.setText(6, act_text)
                raw_combo = super(FastBOMTreeWidget, self.tree_widget).itemWidget(item, 6)
                if isinstance(raw_combo, QComboBox) and raw_combo.currentIndex() != target_idx:
                    raw_combo.blockSignals(True)
                    raw_combo.setCurrentIndex(target_idx)
                    raw_combo.blockSignals(False)
            for i in range(item.childCount()):
                visit(item.child(i))

        for i in range(self.tree_widget.topLevelItemCount()):
            visit(self.tree_widget.topLevelItem(i))

        # Update review mode UI count
        self._update_review_mode_ui()

        # Re-run simulation preview & tree filters
        self._apply_simulation_preview()
        self._apply_tree_filters()

    def _apply_simulation_preview(self, preserve_hidden: bool = False) -> None:
        """Apply visual styling (highlighting, dimming, or hiding) according to current rule actions."""
        preview_enabled = self.chk_preview.isChecked()
        hide_pruned = self.chk_hide_pruned.isChecked()

        total_nodes = 0
        surviving_nodes = 0

        self.tree_widget.setUpdatesEnabled(False)
        try:
            def traverse(item: QTreeWidgetItem, ancestor_action: str | None) -> None:
                nonlocal total_nodes, surviving_nodes
                total_nodes += 1

                data = item.data(0, Qt.ItemDataRole.UserRole) or {}
                node_key = data.get("node_key", "")
                node_action = self.node_rule_actions.get(node_key, "none")
                if node_action == "none" and not self.node_rule_actions:
                    # Fallback to rule_actions if node_rule_actions is empty (e.g. programmatic test call before tree populated)
                    clean_name = (data.get("item_name") or "").strip().upper()
                    node_action = self.rule_actions.get(clean_name, "none")

                # Determine effective action on this node
                # If an ancestor in THIS branch is 'prune_node' or 'prune_children', this child is pruned!
                is_pruned = False
                if ancestor_action in ("prune_node", "prune_children"):
                    is_pruned = True
                elif node_action == "prune_node":
                    is_pruned = True

                if not is_pruned:
                    surviving_nodes += 1

                # Visual state determination
                if not preview_enabled:
                    target_state = "normal"
                elif node_action == "prune_node":
                    target_state = "hidden" if hide_pruned else "rule1"
                elif node_action == "prune_children":
                    target_state = "rule2"
                elif is_pruned:
                    target_state = "hidden" if hide_pruned else "dimmed"
                else:
                    target_state = "normal"

                current_state = getattr(item, "_visual_state", None)
                if current_state != target_state:
                    item._visual_state = target_state
                    if target_state == "hidden":
                        item.setHidden(True)
                    elif target_state == "dimmed":
                        if not preserve_hidden or not item.isHidden():
                            item.setHidden(False)
                        self._set_item_dimmed(item)
                    elif target_state == "rule2":
                        if not preserve_hidden or not item.isHidden():
                            item.setHidden(False)
                        self._set_item_rule2_highlight(item)
                    elif target_state == "rule1":
                        if not preserve_hidden or not item.isHidden():
                            item.setHidden(False)
                        self._set_item_rule1_highlight(item)
                    else:  # normal
                        if not preserve_hidden or not item.isHidden():
                            item.setHidden(False)
                        self._reset_item_visuals(item)

                # Recurse to children with updated ancestor state
                next_ancestor = node_action if node_action in ("prune_node", "prune_children") else ancestor_action
                for c_idx in range(item.childCount()):
                    traverse(item.child(c_idx), next_ancestor)

            for top_idx in range(self.tree_widget.topLevelItemCount()):
                traverse(self.tree_widget.topLevelItem(top_idx), None)
        finally:
            self.tree_widget.setUpdatesEnabled(True)

        # Update KPI statistics
        self.lbl_stats_total.setText(t("bom_visual.stats_total", count=f"{total_nodes:,}"))
        pct_reduction = 0.0
        if total_nodes > 0:
            pct_reduction = ((total_nodes - surviving_nodes) / total_nodes) * 100
        self.lbl_stats_filtered.setText(
            t(
                "bom_visual.stats_filtered",
                count=f"{surviving_nodes:,}",
                pct=f"{pct_reduction:.1f}",
            )
        )
        node_count = len(self.node_rule_actions) if self.node_rule_actions else len(self.rule_actions)
        rule_total = len(getattr(self, "existing_model_rules", []) or [])
        suffix = t("bom_visual.stats_rules_suffix", total=rule_total) if rule_total else ""
        self.lbl_stats_rules.setText(
            t("bom_visual.stats_rules", count=node_count, suffix=suffix)
        )

    def _get_style_resources(self) -> dict[str, Any]:
        """Cache QBrush and QFont objects to avoid tens of thousands of allocations per styling pass."""
        is_dark = get_theme_manager().is_dark()
        cache = getattr(self, "_style_cache", None)
        if cache and cache.get("is_dark") == is_dark:
            return cache

        font_normal = self.font()
        font_strike = QFont(font_normal)
        font_strike.setStrikeOut(True)

        res = {
            "is_dark": is_dark,
            "font_normal": font_normal,
            "font_strike": font_strike,
            "trans_bg": QBrush(QColor(0, 0, 0, 0)),
            "normal_fg": QBrush(QColor("#F1F5F9" if is_dark else "#0F172A")),
            "dimmed_fg": QBrush(QColor("#64748B" if is_dark else "#94A3B8")),
            "rule2_bg": QBrush(QColor("#451A03" if is_dark else "#FEF3C7")),
            "rule2_fg": QBrush(QColor("#FBBF24" if is_dark else "#D97706")),
            "rule1_bg": QBrush(QColor("#450A0A" if is_dark else "#FEE2E2")),
            "rule1_fg": QBrush(QColor("#F87171" if is_dark else "#EF4444")),
        }
        self._style_cache = res
        return res

    def _reset_item_visuals(self, item: QTreeWidgetItem) -> None:
        """Reset font and background colors to normal."""
        res = self._get_style_resources()
        font = res["font_normal"]
        bg = res["trans_bg"]
        fg = res["normal_fg"]
        for col in range(6):
            item.setFont(col, font)
            item.setBackground(col, bg)
            item.setForeground(col, fg)

    def _set_item_dimmed(self, item: QTreeWidgetItem) -> None:
        """Dim node and strikethrough font to show it is eliminated in the output."""
        res = self._get_style_resources()
        font = res["font_strike"]
        bg = res["trans_bg"]
        fg = res["dimmed_fg"]
        for col in range(6):
            item.setFont(col, font)
            item.setBackground(col, bg)
            item.setForeground(col, fg)

    def _set_item_rule2_highlight(self, item: QTreeWidgetItem) -> None:
        """Highlight Rule 2 assembly (kept, but its children pruned)."""
        res = self._get_style_resources()
        font = res["font_normal"]
        bg = res["rule2_bg"]
        fg = res["rule2_fg"]
        for col in range(6):
            item.setFont(col, font)
            item.setBackground(col, bg)
            item.setForeground(col, fg)

    def _set_item_rule1_highlight(self, item: QTreeWidgetItem) -> None:
        """Highlight Rule 1/4 assembly (node and children completely deleted)."""
        res = self._get_style_resources()
        font = res["font_strike"]
        bg = res["rule1_bg"]
        fg = res["rule1_fg"]
        for col in range(6):
            item.setFont(col, font)
            item.setBackground(col, bg)
            item.setForeground(col, fg)

    def _expand_to_level_2(self) -> None:
        """Expand tree nodes up to level 2, collapsing deeper nodes."""
        self.tree_widget.setUpdatesEnabled(False)
        try:
            def visit(item: QTreeWidgetItem) -> None:
                data = item.data(0, Qt.ItemDataRole.UserRole)
                level = data.get("level", 1) if data else 1
                if level <= 2:
                    item.setExpanded(True)
                    for i in range(item.childCount()):
                        visit(item.child(i))
                else:
                    item.setExpanded(False)

            for i in range(self.tree_widget.topLevelItemCount()):
                visit(self.tree_widget.topLevelItem(i))
        finally:
            self.tree_widget.setUpdatesEnabled(True)

    def _update_review_mode_ui(self) -> None:
        """Update review mode checkbox text with current rule count."""
        count = len(self.configured_nodes) if self.configured_nodes else len(self.rule_actions)
        self.chk_review_rules.setText(t("bom_visual.chk_review_rules", count=count))

    def _on_review_mode_toggled(self, checked: bool) -> None:
        """Handle toggle of review / audit mode."""
        self.combo_rule_filter.setEnabled(checked)
        self._apply_tree_filters()

    def _on_search_text_changed(self, text: str) -> None:
        """Debounce search tree filtering (~250ms) in interactive GUI sessions."""
        if should_run_async(self._debounce_search_async):
            self._search_debounce_timer.start()
            return
        self._search_debounce_timer.stop()
        self._apply_tree_filters()

    def _on_search_next(self) -> None:
        """Cycle to next search match in tree."""
        if self._search_debounce_timer.isActive():
            self._search_debounce_timer.stop()
            self._apply_tree_filters()
            return
        if not self._search_matching_items:
            return
        total = len(self._search_matching_items)
        self._search_match_index = (self._search_match_index + 1) % total
        item = self._search_matching_items[self._search_match_index]
        self.tree_widget.setCurrentItem(item)
        self.tree_widget.scrollToItem(item)
        if self.txt_search.text().strip():
            self.lbl_search_status.setText(
                t("bom_visual.search_status_match", current=self._search_match_index + 1, total=total)
            )

    def _on_search_prev(self) -> None:
        """Cycle to previous search match in tree."""
        if self._search_debounce_timer.isActive():
            self._search_debounce_timer.stop()
            self._apply_tree_filters()
            return
        if not self._search_matching_items:
            return
        total = len(self._search_matching_items)
        self._search_match_index = (self._search_match_index - 1) % total
        item = self._search_matching_items[self._search_match_index]
        self.tree_widget.setCurrentItem(item)
        self.tree_widget.scrollToItem(item)
        if self.txt_search.text().strip():
            self.lbl_search_status.setText(
                t("bom_visual.search_status_match", current=self._search_match_index + 1, total=total)
            )

    def _on_search_tree(self, query: str) -> None:
        """Filter / highlight matching nodes on tree (backward-compatible API)."""
        if self.txt_search.text() != query:
            self.txt_search.blockSignals(True)
            self.txt_search.setText(query)
            self.txt_search.blockSignals(False)
        self._apply_tree_filters()

    def _apply_tree_filters(self) -> None:
        """Filter and highlight tree nodes based on search query and review mode toggle."""
        if hasattr(self, "_search_debounce_timer") and self._search_debounce_timer.isActive():
            self._search_debounce_timer.stop()
        query = self.txt_search.text().strip()
        review_mode = self.chk_review_rules.isChecked()
        rule_filter_type = self.combo_rule_filter.currentData() if review_mode else "all"

        self._search_matching_items = []

        if not query and not review_mode:
            # Full normal view
            self.lbl_search_status.setText("")
            self._search_match_index = -1
            self.tree_widget.setUpdatesEnabled(False)
            try:
                def restore(item: QTreeWidgetItem) -> None:
                    item._visual_state = None
                    item.setBackground(0, QColor(0, 0, 0, 0))
                    item.setHidden(False)
                    for i in range(item.childCount()):
                        restore(item.child(i))

                for i in range(self.tree_widget.topLevelItemCount()):
                    restore(self.tree_widget.topLevelItem(i))
            finally:
                self.tree_widget.setUpdatesEnabled(True)

            self._apply_simulation_preview(preserve_hidden=False)
            return

        self.tree_widget.setUpdatesEnabled(False)
        try:
            def visit(item: QTreeWidgetItem, under_rule_node: bool = False) -> tuple[bool, bool]:
                data = item.data(0, Qt.ItemDataRole.UserRole) or {}
                node_key = data.get("node_key", "")
                name = item.text(0)
                code = item.text(2)
                level = data.get("level", 1)
                has_children = data.get("has_children", False)
                item_type = data.get("item_type", "")
                action = self.node_rule_actions.get(node_key, "none")
                if action == "none" and not self.node_rule_actions:
                    clean_name = (data.get("item_name") or "").strip().upper()
                    action = self.rule_actions.get(clean_name, "none")

                # Review mode check
                is_rule_node = False
                if action != "none":
                    if rule_filter_type == "all":
                        is_rule_node = True
                    elif rule_filter_type == "prune_children" and action == "prune_children":
                        is_rule_node = True
                    elif rule_filter_type == "prune_node" and action == "prune_node":
                        is_rule_node = True

                # Search query check
                matches_search = True
                if query:
                    matches_search = _node_matches_query(
                        name=name,
                        code=code,
                        level=level,
                        has_children=has_children,
                        item_type=item_type,
                        action=action,
                        raw_query=query,
                    )

                if review_mode and query:
                    is_direct_match = is_rule_node and matches_search
                elif review_mode:
                    is_direct_match = is_rule_node
                elif query:
                    is_direct_match = matches_search
                else:
                    is_direct_match = True

                if is_direct_match:
                    self._search_matching_items.append(item)

                child_matches = False
                next_under_rule = under_rule_node or is_direct_match
                for i in range(item.childCount()):
                    c_matches, _ = visit(item.child(i), under_rule_node=next_under_rule)
                    if c_matches:
                        child_matches = True

                has_or_contains_rule = is_direct_match or child_matches

                if review_mode and not query:
                    should_show = has_or_contains_rule or under_rule_node
                    item.setHidden(not should_show)
                    if child_matches:
                        item.setExpanded(True)
                    elif is_direct_match and not child_matches:
                        item.setExpanded(False)
                else:
                    should_show = is_direct_match or child_matches
                    item.setHidden(not should_show)
                    if should_show and child_matches:
                        item.setExpanded(True)

                if is_direct_match and query:
                    item.setBackground(0, QColor("#38BDF855"))
                else:
                    item.setBackground(0, QColor(0, 0, 0, 0))

                return has_or_contains_rule, should_show

            for i in range(self.tree_widget.topLevelItemCount()):
                visit(self.tree_widget.topLevelItem(i))
        finally:
            self.tree_widget.setUpdatesEnabled(True)

        total_matches = len(self._search_matching_items)
        if query:
            if total_matches > 0:
                self._search_match_index = 0
                curr = self._search_matching_items[0]
                self.tree_widget.setCurrentItem(curr)
                self.tree_widget.scrollToItem(curr)
                self.lbl_search_status.setText(
                    t("bom_visual.search_status_match", current=1, total=total_matches)
                )
            else:
                self._search_match_index = -1
                self.lbl_search_status.setText(t("bom_visual.search_status_zero"))
        elif review_mode:
            self.lbl_search_status.setText(
                t("bom_visual.search_status_review", count=total_matches)
            )
            if total_matches > 0:
                self._search_match_index = 0
                curr = self._search_matching_items[0]
                self.tree_widget.setCurrentItem(curr)
                self.tree_widget.scrollToItem(curr)
            else:
                self._search_match_index = -1
        else:
            self.lbl_search_status.setText("")
            self._search_match_index = -1

        self._apply_simulation_preview(preserve_hidden=True)
        if query:
            for m_item in self._search_matching_items:
                m_item.setBackground(0, QColor("#38BDF855"))

    def _refresh_unmatched_rules_tab(self) -> None:
        """Populate Tab 2 with DB rules that did not match any node on the loaded BOM tree."""
        if not hasattr(self, "unmatched_rules_table"):
            return

        total_rules = len(self.existing_model_rules)
        matched_ids = set(self._rule_id_to_node_keys.keys())
        unmatched_rules = [r for r in self.existing_model_rules if r.id not in matched_ids]
        unmatched_count = len(unmatched_rules)
        matched_count = total_rules - unmatched_count

        if hasattr(self, "main_tabs"):
            self.main_tabs.setTabText(1, t("bom_visual.tab_unmatched", count=unmatched_count))

        if self.raw_tree is None:
            self.lbl_unmatched_summary.setText(
                t("bom_visual.unmatched_summary_no_tree", total=total_rules)
            )
        else:
            self.lbl_unmatched_summary.setText(
                t(
                    "bom_visual.unmatched_summary",
                    model=self.current_model or "-",
                    matched=matched_count,
                    unmatched=unmatched_count,
                    total=total_rules,
                )
            )

        self.unmatched_rules_table.setUpdatesEnabled(False)
        try:
            self.unmatched_rules_table.setRowCount(0)
            self.unmatched_rules_table.setRowCount(unmatched_count)
            for row_idx, r in enumerate(unmatched_rules):
                id_item = QTableWidgetItem(str(r.id or "-"))
                id_item.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
                id_item.setData(Qt.ItemDataRole.UserRole, r.id)
                self.unmatched_rules_table.setItem(row_idx, 0, id_item)

                name_item = QTableWidgetItem(r.item_name or "-")
                self.unmatched_rules_table.setItem(row_idx, 1, name_item)

                mm = r.match_mode.value if hasattr(r.match_mode, "value") else str(r.match_mode or "Full_name")
                mode_item = QTableWidgetItem(mm)
                mode_item.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
                self.unmatched_rules_table.setItem(row_idx, 2, mode_item)

                code_item = QTableWidgetItem(r.part_code or "-")
                code_item.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
                self.unmatched_rules_table.setItem(row_idx, 3, code_item)

                notes_item = QTableWidgetItem(r.notes or "")
                self.unmatched_rules_table.setItem(row_idx, 4, notes_item)

                btn_del = QPushButton(t("bom_visual.btn_delete_rule_inline"))
                btn_del.setAutoDefault(False)
                btn_del.setDefault(False)
                btn_del.setStyleSheet(
                    "background-color: #DC2626; color: white; border: none; "
                    "border-radius: 4px; padding: 3px 8px; font-weight: bold;"
                )
                if r.id is not None:
                    btn_del.clicked.connect(lambda _chk=False, rid=int(r.id): self._on_delete_unmatched_rule(rid))
                else:
                    btn_del.setEnabled(False)
                cell_box = QWidget()
                cell_lay = QHBoxLayout(cell_box)
                cell_lay.setContentsMargins(4, 2, 4, 2)
                cell_lay.setAlignment(Qt.AlignmentFlag.AlignCenter)
                cell_lay.addWidget(btn_del)
                self.unmatched_rules_table.setCellWidget(row_idx, 5, cell_box)
        finally:
            self.unmatched_rules_table.setUpdatesEnabled(True)

        self._filter_unmatched_table(self.txt_unmatched_search.text())

    def _filter_unmatched_table(self, query: str) -> None:
        """Filter rows in Tab 2 unmatched DB rules table by item_name, part_code, mode, or notes."""
        if not hasattr(self, "unmatched_rules_table"):
            return
        q = (query or "").strip().lower()
        for row in range(self.unmatched_rules_table.rowCount()):
            if not q:
                self.unmatched_rules_table.setRowHidden(row, False)
                continue
            row_text = " ".join(
                (self.unmatched_rules_table.item(row, col).text() if self.unmatched_rules_table.item(row, col) else "")
                for col in range(5)
            ).lower()
            self.unmatched_rules_table.setRowHidden(row, q not in row_text)

    def _on_delete_unmatched_rule(self, rule_id: int) -> None:
        """Delete an unmatched DB rule directly from Tab 2."""
        r_obj = self._existing_rules_by_id.get(rule_id)
        label = (r_obj.item_name or r_obj.part_code or f"#{rule_id}") if r_obj else f"#{rule_id}"
        reply = QMessageBox.question(
            self,
            t("bom_visual.msg_confirm_delete_unmatched_title"),
            t("bom_visual.msg_confirm_delete_unmatched_body", id=rule_id, name=label),
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            QMessageBox.StandardButton.No,
        )
        if reply != QMessageBox.StandardButton.Yes:
            return

        try:
            ok = self.filter_manager.delete_rule(rule_id)
        except Exception as ex:
            QMessageBox.critical(
                self,
                t("bom_visual.msg_save_error_title"),
                t("bom_visual.msg_save_error_body", error=sanitize_error_for_user(ex)),
            )
            return

        if ok:
            self.existing_model_rules = [r for r in self.existing_model_rules if r.id != rule_id]
            self._existing_rules_by_id.pop(rule_id, None)
            self._rule_action_by_id.pop(rule_id, None)
            self._refresh_unmatched_rules_tab()
            if self.current_model:
                self.rules_saved.emit(self.current_model, len(self.existing_model_rules))

    @staticmethod
    def _build_updated_rule_notes(orig_notes: str | None, new_action: str) -> str:
        """Build updated rule notes preserving custom notes and [branch: ...] while updating action tag."""
        raw = orig_notes or ""
        branch_tags = re.findall(r"\[branch:\s*[^\]]+\]", raw)

        # Strip prior branch tags and old action markers cleanly
        cleaned = re.sub(r"\[branch:\s*[^\]]+\]", "", raw)
        cleaned = re.sub(r"\[(?:prune_node|prune_children)\]", "", cleaned, flags=re.IGNORECASE)
        vi_cat = get_i18n()._catalogs.get("vi", {})
        for token in (
            t("bom_visual.note_prune_node"),
            t("bom_visual.note_prune_children"),
            vi_cat.get("bom_visual.note_prune_node", ""),
            vi_cat.get("bom_visual.note_prune_children", ""),
            "prune_node",
            "prune_children",
        ):
            if token:
                cleaned = re.sub(re.escape(token), "", cleaned, flags=re.IGNORECASE)
        cleaned = re.sub(r"\(\s*[/|,-]?\s*\)", "", cleaned)
        cleaned = re.sub(r"\s{2,}", " ", cleaned).strip(" -|/")

        if new_action == "prune_node":
            act_label = t("bom_visual.note_prune_node")
            if "loại bỏ cả cụm" not in act_label.lower() and "prune_node" not in act_label.lower():
                act_label = f"{act_label} [prune_node]"
        else:
            act_label = t("bom_visual.note_prune_children")
            if "cắt con" not in act_label.lower() and "prune_children" not in act_label.lower():
                act_label = f"{act_label} [prune_children]"

        base_part = cleaned or t("bom_visual.note_auto_base")
        result = f"{base_part} ({act_label})"
        for b_tag in branch_tags:
            result += f" {b_tag}"
        return result

    def _on_save_rules(self) -> None:
        """Persist diff-based rule changes (delete / update / add) into SQLite without duplicating or overwriting untouched rules."""
        model_name = self.combo_model.currentText().strip()
        if not model_name:
            QMessageBox.warning(
                self,
                t("bom_visual.msg_missing_model_title"),
                t("bom_visual.msg_missing_model_body"),
            )
            self.combo_model.setFocus()
            return

        # 1. Compute candidate deletions from nodes explicitly cleared to 'none'
        candidate_delete_rids: set[int] = set()
        for nk in self._user_modified_node_keys:
            if self.node_rule_actions.get(nk, "none") == "none":
                for rid in self._node_matched_rule_ids.get(nk, []):
                    if rid in self._existing_rules_by_id:
                        candidate_delete_rids.add(rid)

        delete_rule_ids: set[int] = set()
        for rid in sorted(candidate_delete_rids):
            all_nodes_for_rule = self._rule_id_to_node_keys.get(rid, [])
            other_active_nodes = [
                ok_nk
                for ok_nk in all_nodes_for_rule
                if not (ok_nk in self._user_modified_node_keys and self.node_rule_actions.get(ok_nk, "none") == "none")
            ]
            if other_active_nodes:
                orig_r = self._existing_rules_by_id.get(rid)
                mm = (
                    orig_r.match_mode.value
                    if (orig_r and hasattr(orig_r.match_mode, "value"))
                    else str(getattr(orig_r, "match_mode", "Full_name") or "Full_name")
                )
                r_label = (orig_r.item_name or orig_r.part_code or f"#{rid}") if orig_r else f"#{rid}"
                reply_shared = QMessageBox.question(
                    self,
                    t("bom_visual.msg_confirm_shared_rule_delete_title"),
                    t(
                        "bom_visual.msg_confirm_shared_rule_delete_body",
                        id=rid,
                        name=r_label,
                        mode=mm,
                        count=len(all_nodes_for_rule),
                    ),
                    QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
                    QMessageBox.StandardButton.No,
                )
                if reply_shared == QMessageBox.StandardButton.Yes:
                    delete_rule_ids.add(rid)
            else:
                delete_rule_ids.add(rid)

        # 2. Compute updates and additions from active configured nodes (or legacy rule_actions)
        update_ops: dict[int, tuple[Any, str]] = {}
        add_ops: list[dict[str, Any]] = []
        seen_add_keys: set[tuple[str, str, str, str]] = set()

        if self.configured_nodes:
            for node_key, n_info in self.configured_nodes.items():
                act = n_info.get("action")
                if not act or act == "none":
                    continue
                raw_matched = n_info.get("matched_rule_ids") or self._node_matched_rule_ids.get(node_key, [])
                surviving_ids = [
                    rid for rid in raw_matched
                    if rid in self._existing_rules_by_id and rid not in delete_rule_ids
                ]
                if surviving_ids:
                    if node_key in self._user_modified_node_keys:
                        primary_rid = surviving_ids[0]
                        orig_rule = self._existing_rules_by_id[primary_rid]
                        orig_act = self._rule_action_by_id.get(primary_rid, "prune_children")
                        if act != orig_act:
                            update_ops[primary_rid] = (orig_rule, act)
                else:
                    item_name = (n_info.get("item_name") or "").strip().upper()
                    part_code = (n_info.get("part_code") or "").strip().upper()
                    parent_part_code = (n_info.get("parent_part_code") or "").strip().upper()
                    dedup_key = (item_name, part_code, act, parent_part_code)
                    if dedup_key not in seen_add_keys:
                        seen_add_keys.add(dedup_key)
                        add_ops.append(n_info)
        elif self.rule_actions and not self._user_modified_node_keys and not delete_rule_ids:
            for item_name, act in self.rule_actions.items():
                if act and act != "none":
                    clean_name = item_name.strip().upper()
                    part_code = (self.item_part_codes.get(item_name) or "").strip().upper()
                    dedup_key = (clean_name, part_code, act, "")
                    if dedup_key not in seen_add_keys:
                        seen_add_keys.add(dedup_key)
                        add_ops.append({
                            "item_name": item_name,
                            "part_code": self.item_part_codes.get(item_name),
                            "action": act,
                            "parent_part_code": None,
                        })

        # 3. Handle no-op cases cleanly
        if not add_ops and not update_ops and not delete_rule_ids:
            if not self.existing_model_rules and not self.configured_nodes and not self._user_modified_node_keys:
                QMessageBox.warning(
                    self,
                    t("bom_visual.msg_no_rules_title"),
                    t("bom_visual.msg_no_rules_body"),
                )
                return

            def _show_no_changes() -> None:
                self._set_io_busy(False)
                QMessageBox.information(
                    self,
                    t("bom_visual.msg_no_changes_title"),
                    t(
                        "bom_visual.msg_no_changes_body",
                        model=model_name,
                        count=len(self.existing_model_rules),
                    ),
                )

            if self.raw_tree and self.raw_tree.roots and not self._loaded_from_snapshot:
                self._set_io_busy(True)
                self._dispatch_save_tree_snapshot(
                    model_name,
                    self.raw_tree,
                    source_filename=self.file_path.name if self.file_path else "",
                    on_done=_show_no_changes,
                )
            else:
                _show_no_changes()
            return

        # 4. Ask confirmation before persisting diff
        reply = QMessageBox.question(
            self,
            t("bom_visual.msg_confirm_save_title"),
            t(
                "bom_visual.msg_confirm_diff_save_body",
                added=len(add_ops),
                updated=len(update_ops),
                deleted=len(delete_rule_ids),
                model=model_name,
            ),
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            QMessageBox.StandardButton.Yes,
        )
        if reply != QMessageBox.StandardButton.Yes:
            return

        added_count = 0
        updated_count = 0
        deleted_count = 0
        try:
            # Apply deletions
            for rid in sorted(delete_rule_ids):
                if self.filter_manager.delete_rule(rid):
                    deleted_count += 1

            # Apply in-place updates (preserving original match_mode, item_name, part_code)
            for rid, (orig_rule, new_act) in update_ops.items():
                orig_mm = (
                    orig_rule.match_mode.value
                    if hasattr(orig_rule.match_mode, "value")
                    else str(orig_rule.match_mode or "Full_name")
                )
                updated_notes = self._build_updated_rule_notes(orig_rule.notes, new_act)
                if self.filter_manager.update_rule(
                    rule_id=rid,
                    item_name=orig_rule.item_name,
                    match_mode=orig_mm,
                    part_code=orig_rule.part_code,
                    notes=updated_notes,
                ):
                    updated_count += 1

            # Apply new additions
            for r_info in add_ops:
                item_name = r_info.get("item_name") or ""
                part_code = r_info.get("part_code")
                action = r_info.get("action", "prune_children")
                parent_part_code = r_info.get("parent_part_code")
                note_str = t("bom_visual.note_auto_base")
                if action == "prune_node":
                    act_tag = t("bom_visual.note_prune_node")
                    if "loại bỏ cả cụm" not in act_tag.lower() and "prune_node" not in act_tag.lower():
                        act_tag = f"{act_tag} [prune_node]"
                    note_str += f" ({act_tag})"
                else:
                    act_tag = t("bom_visual.note_prune_children")
                    if "cắt con" not in act_tag.lower() and "prune_children" not in act_tag.lower():
                        act_tag = f"{act_tag} [prune_children]"
                    note_str += f" ({act_tag})"
                if parent_part_code:
                    note_str += f" [branch: {parent_part_code}]"

                rule_id = self.filter_manager.add_rule(
                    model_name=model_name,
                    item_name=item_name if item_name else None,
                    match_mode="Full_name",
                    part_code=part_code,
                    notes=note_str,
                )
                if rule_id > 0:
                    added_count += 1

            total_rules = len(self.filter_manager.get_rules_for_model(model_name))
            # Notify parent immediately after DB mutations succeed so closing the dialog
            # while the optional background snapshot save is in flight cannot leave UI stale.
            self.rules_saved.emit(model_name, total_rules)

            def _finish_save_dialog() -> None:
                self._set_io_busy(False)
                QMessageBox.information(
                    self,
                    t("bom_visual.msg_save_success_title"),
                    t(
                        "bom_visual.msg_save_diff_success_body",
                        added=added_count,
                        updated=updated_count,
                        deleted=deleted_count,
                        total=total_rules,
                        model=model_name,
                    ),
                )
                self.accept()

            if self.raw_tree and self.raw_tree.roots and not self._loaded_from_snapshot:
                self._set_io_busy(True)
                self._dispatch_save_tree_snapshot(
                    model_name,
                    self.raw_tree,
                    source_filename=self.file_path.name if self.file_path else "",
                    on_done=_finish_save_dialog,
                )
            else:
                _finish_save_dialog()
        except Exception as ex:
            self._set_io_busy(False)
            logger.error("Lỗi khi lưu quy tắc vào CSDL: %s", ex)
            QMessageBox.critical(
                self,
                t("bom_visual.msg_save_error_title"),
                t("bom_visual.msg_save_error_body", error=sanitize_error_for_user(ex)),
            )
