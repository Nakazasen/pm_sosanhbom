"""Smart Interactive Column Resizing & Auto-Fit Utilities for PyQt6 Tables/Trees.

Provides Excel-like interactive column resizing combined with intelligent content-aware
auto-fitting for all QTableWidget and QTreeWidget instances across the application:
- Every visible column uses QHeaderView.ResizeMode.Interactive so users can freely drag
  any column border left or right with the mouse.
- Smart content + header + cell-widget (QComboBox, QPushButton, QDateEdit, QCheckBox)
  width calculation with configurable min/max bounds.
- Automatic distribution of extra viewport width to designated flex/stretch columns
  without locking column borders.
- Excel-style double-click on column header divider handles to auto-fit that column,
  plus a right-click header context menu to auto-fit one or all columns.
"""

from __future__ import annotations

import logging
import weakref
from typing import Dict, Iterable, List, Optional, Union

from PyQt6.QtCore import QPoint, Qt, QTimer
from PyQt6.QtGui import QAction, QFontMetrics
from PyQt6.QtWidgets import (
    QAbstractItemView,
    QComboBox,
    QHeaderView,
    QMenu,
    QTableView,
    QTableWidget,
    QTreeView,
    QTreeWidget,
    QTreeWidgetItemIterator,
    QWidget,
)

logger = logging.getLogger(__name__)

TableOrTree = Union[QTableWidget, QTreeWidget, QTableView, QTreeView]


def _get_header(view: TableOrTree) -> Optional[QHeaderView]:
    """Return the horizontal QHeaderView for a table or tree widget."""
    if isinstance(view, (QTableView, QTableWidget)):
        return view.horizontalHeader()
    if isinstance(view, (QTreeView, QTreeWidget)):
        return view.header()
    return None


def _get_column_count(view: TableOrTree) -> int:
    """Return the total logical column count of a table or tree widget."""
    if hasattr(view, "columnCount"):
        return int(view.columnCount())
    model = view.model()
    return int(model.columnCount()) if model is not None else 0


def _is_column_hidden(view: TableOrTree, col: int) -> bool:
    """Return True if the specified column is hidden."""
    if hasattr(view, "isColumnHidden"):
        return bool(view.isColumnHidden(col))
    header = _get_header(view)
    return bool(header.isSectionHidden(col)) if header is not None else False


def _get_header_text(view: TableOrTree, col: int) -> str:
    """Extract header text for logical column `col`."""
    if isinstance(view, QTableWidget):
        item = view.horizontalHeaderItem(col)
        if item is not None and item.text():
            return item.text()
    elif isinstance(view, QTreeWidget):
        hdr_item = view.headerItem()
        if hdr_item is not None and hdr_item.text(col):
            return hdr_item.text(col)

    model = view.model()
    if model is not None:
        val = model.headerData(col, Qt.Orientation.Horizontal, Qt.ItemDataRole.DisplayRole)
        if val is not None:
            return str(val)
    return ""


def compute_optimal_column_width(
    view: TableOrTree,
    col: int,
    *,
    min_width: int = 45,
    max_width: int = 520,
    max_sample_rows: int = 150,
) -> int:
    """Compute the optimal pixel width for column `col` based on header, items, and cell widgets."""
    header = _get_header(view)
    if header is None:
        return min_width

    # 1. Measure Header Text Width
    hdr_font = header.font()
    hdr_font.setBold(True)
    fm_hdr = QFontMetrics(hdr_font)
    hdr_text = _get_header_text(view, col)
    hdr_w = 0
    if hdr_text:
        lines = hdr_text.splitlines() or [hdr_text]
        hdr_w = max(fm_hdr.horizontalAdvance(line.strip()) for line in lines) + 28

    best_w = max(min_width, hdr_w)
    fm_cell = QFontMetrics(view.font())

    # 2. Measure Cell Items & Cell Widgets
    if isinstance(view, QTableWidget):
        row_count = view.rowCount()
        sampled = 0
        for r in range(row_count):
            if view.isRowHidden(r):
                continue
            sampled += 1
            if sampled > max_sample_rows:
                break

            # Item text measurement
            item = view.item(r, col)
            if item is not None:
                txt = item.text()
                if txt:
                    item_fm = fm_cell
                    lines = txt.splitlines() or [txt]
                    txt_w = max(item_fm.horizontalAdvance(line) for line in lines) + 24
                    if txt_w > best_w:
                        best_w = txt_w

            # Cell widget measurement (QComboBox, QDateEdit, QPushButton containers, etc.)
            widget = view.cellWidget(r, col)
            if widget is not None:
                if isinstance(widget, QComboBox):
                    # Fix left-clipping on editable QComboBox by resetting cursor position to 0
                    if widget.isEditable() and widget.lineEdit() is not None:
                        le = widget.lineEdit()
                        if le is not None and not le.hasFocus():
                            le.setCursorPosition(0)
                    combo_txt = widget.currentText().strip()
                    w_fm = QFontMetrics(widget.font())
                    combo_w = w_fm.horizontalAdvance(combo_txt) + 42 if combo_txt else 80
                    hint_w = widget.minimumSizeHint().width() + 8
                    w_req = max(combo_w, min(hint_w, 240))
                else:
                    hint = widget.sizeHint()
                    min_hint = widget.minimumSizeHint()
                    w_req = max(hint.width(), min_hint.width()) + 12

                if w_req > best_w:
                    best_w = w_req

    elif isinstance(view, QTreeWidget):
        indent_px = max(16, view.indentation())
        it = QTreeWidgetItemIterator(view)
        sampled = 0
        while it.value() is not None:
            tree_item = it.value()
            it += 1
            if tree_item is None or tree_item.isHidden():
                continue
            sampled += 1
            if sampled > max_sample_rows:
                break

            txt = tree_item.text(col)
            if txt:
                lines = txt.splitlines() or [txt]
                txt_w = max(fm_cell.horizontalAdvance(line) for line in lines) + 24
                if col == 0:
                    depth = 0
                    p = tree_item.parent()
                    while p is not None:
                        depth += 1
                        p = p.parent()
                    txt_w += (depth + 1) * indent_px + 28
                if txt_w > best_w:
                    best_w = txt_w

    return max(min_width, min(best_w, max_width))


class TableColumnResizer:
    """Controller that manages interactive resizing and smart auto-fit for a table/tree."""

    def __init__(
        self,
        view: TableOrTree,
        *,
        min_section_size: int = 42,
        default_widths: Optional[Dict[int, int]] = None,
        min_widths: Optional[Dict[int, int]] = None,
        max_widths: Optional[Dict[int, int]] = None,
        stretch_cols: Optional[Iterable[int]] = None,
    ) -> None:
        self._view_ref: weakref.ReferenceType[TableOrTree] = weakref.ref(view)
        self.min_section_size: int = max(32, min_section_size)
        self.default_widths: Dict[int, int] = dict(default_widths or {})
        self.min_widths: Dict[int, int] = dict(min_widths or {})
        self.max_widths: Dict[int, int] = dict(max_widths or {})
        self.stretch_cols: List[int] = list(stretch_cols or [])
        self._is_programmatic_resize: bool = False

        self._configure_header()

    @property
    def view(self) -> Optional[TableOrTree]:
        return self._view_ref()

    def _configure_header(self) -> None:
        view = self.view
        if view is None:
            return
        header = _get_header(view)
        if header is None:
            return

        header.setMinimumSectionSize(self.min_section_size)
        header.setStretchLastSection(False)
        header.setCascadingSectionResizes(False)
        header.setSectionsMovable(False)

        col_count = _get_column_count(view)
        self._is_programmatic_resize = True
        try:
            for c in range(col_count):
                header.setSectionResizeMode(c, QHeaderView.ResizeMode.Interactive)
                if c in self.default_widths:
                    header.resizeSection(c, self.default_widths[c])
                elif c in self.min_widths:
                    header.resizeSection(c, self.min_widths[c])
        finally:
            self._is_programmatic_resize = False

        # Smooth pixel scrolling when user widens columns beyond viewport
        view.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAsNeeded)
        view.setHorizontalScrollMode(QAbstractItemView.ScrollMode.ScrollPerPixel)

        # Connect Excel-like double-click on column divider handle
        try:
            header.sectionHandleDoubleClicked.disconnect(self._on_handle_double_clicked)
        except Exception:
            pass
        header.sectionHandleDoubleClicked.connect(self._on_handle_double_clicked)

        # Header right-click context menu for quick auto-fit
        if header.contextMenuPolicy() == Qt.ContextMenuPolicy.DefaultContextMenu:
            header.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
            header.customContextMenuRequested.connect(self._on_header_context_menu)

    def ensure_interactive_modes(self) -> None:
        """Ensure every column remains in Interactive resize mode."""
        view = self.view
        if view is None:
            return
        header = _get_header(view)
        if header is None:
            return
        col_count = _get_column_count(view)
        for c in range(col_count):
            if header.sectionResizeMode(c) != QHeaderView.ResizeMode.Interactive:
                header.setSectionResizeMode(c, QHeaderView.ResizeMode.Interactive)

    def auto_fit_column(self, col: int, *, respect_default_floor: bool = False) -> int:
        """Auto-fit a single column to its header + content + cell widgets."""
        view = self.view
        if view is None:
            return 0
        header = _get_header(view)
        if header is None or _is_column_hidden(view, col):
            return 0

        self.ensure_interactive_modes()
        min_w = self.min_widths.get(col, self.min_section_size)
        if respect_default_floor and col in self.default_widths:
            min_w = max(min_w, self.default_widths[col])
        max_w = self.max_widths.get(col, 560)

        opt_w = compute_optimal_column_width(
            view,
            col,
            min_width=min_w,
            max_width=max_w,
        )
        self._is_programmatic_resize = True
        try:
            header.resizeSection(col, opt_w)
        finally:
            self._is_programmatic_resize = False
        return opt_w

    def auto_fit_all_columns(self, *, respect_default_floor: bool = True, fill_viewport: bool = True) -> None:
        """Auto-fit all visible columns and optionally expand stretch_cols to fill the viewport."""
        view = self.view
        if view is None:
            return
        header = _get_header(view)
        if header is None:
            return

        self.ensure_interactive_modes()
        col_count = _get_column_count(view)

        self._is_programmatic_resize = True
        try:
            for c in range(col_count):
                if _is_column_hidden(view, c):
                    continue
                min_w = self.min_widths.get(c, self.min_section_size)
                if respect_default_floor and c in self.default_widths:
                    min_w = max(min_w, self.default_widths[c])
                max_w = self.max_widths.get(c, 520)

                opt_w = compute_optimal_column_width(
                    view,
                    c,
                    min_width=min_w,
                    max_width=max_w,
                )
                header.resizeSection(c, opt_w)

            if fill_viewport:
                self._distribute_extra_viewport_width()
        finally:
            self._is_programmatic_resize = False

    def _distribute_extra_viewport_width(self) -> None:
        """If total visible column widths are narrower than the viewport, expand stretch_cols."""
        view = self.view
        if view is None:
            return
        header = _get_header(view)
        viewport = view.viewport()
        if header is None or viewport is None:
            return

        vp_w = viewport.width()
        if vp_w <= 100:
            return

        col_count = _get_column_count(view)
        vis_cols = [c for c in range(col_count) if not _is_column_hidden(view, c)]
        if not vis_cols:
            return

        total_w = sum(header.sectionSize(c) for c in vis_cols)
        extra = vp_w - total_w - 2
        if extra <= 4:
            return

        targets = [c for c in self.stretch_cols if c in vis_cols]
        if not targets:
            targets = [vis_cols[-1]]

        share = extra // len(targets)
        remainder = extra % len(targets)
        self._is_programmatic_resize = True
        try:
            for idx, c in enumerate(targets):
                add_w = share + (remainder if idx == len(targets) - 1 else 0)
                if add_w > 0:
                    header.resizeSection(c, header.sectionSize(c) + add_w)
        finally:
            self._is_programmatic_resize = False

    def _on_handle_double_clicked(self, logical_index: int) -> None:
        """Excel-style double-click on column border handle: smart auto-fit that column."""
        QTimer.singleShot(0, lambda idx=logical_index: self.auto_fit_column(idx, respect_default_floor=False))

    def _on_header_context_menu(self, pos: QPoint) -> None:
        """Show right-click context menu on header for one-click column auto-fitting."""
        view = self.view
        if view is None:
            return
        header = _get_header(view)
        if header is None:
            return

        from src.ui.i18n import t

        logical_col = header.logicalIndexAt(pos)
        menu = QMenu(header)

        if logical_col >= 0 and not _is_column_hidden(view, logical_col):
            col_title = _get_header_text(view, logical_col).replace("\n", " ").strip()
            act_one = QAction(t("common.auto_fit_col", col=col_title or logical_col + 1), menu)
            act_one.triggered.connect(lambda: self.auto_fit_column(logical_col, respect_default_floor=False))
            menu.addAction(act_one)

        act_all = QAction(t("common.auto_fit_all_cols"), menu)
        act_all.triggered.connect(lambda: self.auto_fit_all_columns(respect_default_floor=False, fill_viewport=True))
        menu.addAction(act_all)

        menu.exec(header.mapToGlobal(pos))


def setup_interactive_table(
    view: TableOrTree,
    *,
    min_section_size: int = 42,
    default_widths: Optional[Dict[int, int]] = None,
    min_widths: Optional[Dict[int, int]] = None,
    max_widths: Optional[Dict[int, int]] = None,
    stretch_cols: Optional[Iterable[int]] = None,
    auto_fit: bool = True,
) -> TableColumnResizer:
    """Configure a QTableWidget or QTreeWidget for full user drag-resizing and smart auto-fit.

    Stores the TableColumnResizer instance on `view._column_resizer` and performs an initial
    auto-fit pass if `auto_fit=True`.
    """
    existing: Optional[TableColumnResizer] = getattr(view, "_column_resizer", None)
    if isinstance(existing, TableColumnResizer):
        if default_widths is not None:
            existing.default_widths.update(default_widths)
        if min_widths is not None:
            existing.min_widths.update(min_widths)
        if max_widths is not None:
            existing.max_widths.update(max_widths)
        if stretch_cols is not None:
            existing.stretch_cols = list(stretch_cols)
        existing.ensure_interactive_modes()
        if auto_fit:
            existing.auto_fit_all_columns()
        return existing

    resizer = TableColumnResizer(
        view,
        min_section_size=min_section_size,
        default_widths=default_widths,
        min_widths=min_widths,
        max_widths=max_widths,
        stretch_cols=stretch_cols,
    )
    setattr(view, "_column_resizer", resizer)
    if auto_fit:
        resizer.auto_fit_all_columns()
    return resizer


def auto_fit_table_columns(
    view: TableOrTree,
    *,
    respect_default_floor: bool = True,
    fill_viewport: bool = True,
) -> None:
    """Trigger smart content-aware column width adjustment on a table or tree widget."""
    resizer: Optional[TableColumnResizer] = getattr(view, "_column_resizer", None)
    if not isinstance(resizer, TableColumnResizer):
        resizer = setup_interactive_table(view, auto_fit=False)
    resizer.auto_fit_all_columns(
        respect_default_floor=respect_default_floor,
        fill_viewport=fill_viewport,
    )
