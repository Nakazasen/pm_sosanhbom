"""Shared reusable PyQt6 widget primitives.

Eliminates duplicated `NoScrollComboBox` and `_NumericTableItem` definitions
across GUI dialogs and views.
"""

from __future__ import annotations

from PyQt6.QtWidgets import QComboBox, QTableWidgetItem


class NoScrollComboBox(QComboBox):
    """QComboBox subclass that ignores mouse wheel events to prevent accidental value changes during scrolling."""

    def wheelEvent(self, e) -> None:  # type: ignore[override]
        e.ignore()


class NumericTableItem(QTableWidgetItem):
    """QTableWidgetItem that sorts numerically using a stored float sort key."""

    def __init__(self, display_text: str, sort_value: float | None = None) -> None:
        super().__init__(display_text)
        self._sort_value = sort_value if sort_value is not None else float("-inf")

    def __lt__(self, other: QTableWidgetItem) -> bool:
        if isinstance(other, NumericTableItem):
            return self._sort_value < other._sort_value
        return super().__lt__(other)
