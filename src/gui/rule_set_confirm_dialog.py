"""Ask once which BolocBom rule set a machine model uses, and remember the answer for everyone."""

from __future__ import annotations

from typing import Iterable, Optional

from PyQt6.QtWidgets import (
    QComboBox,
    QDialog,
    QDialogButtonBox,
    QGridLayout,
    QLabel,
    QMessageBox,
    QScrollArea,
    QVBoxLayout,
    QWidget,
)

from src.core.bom_filter_manager import BOMFilterManager, get_bom_filter_manager
from src.gui.styles import apply_smart_dialog_geometry
from src.ui.i18n import t


class RuleSetConfirmDialog(QDialog):
    """One row per machine model. Nothing is preselected for a model that was never confirmed."""

    def __init__(
        self,
        models: Iterable[str],
        manager: BOMFilterManager,
        parent: Optional[QWidget] = None,
        *,
        require_all: bool = True,
    ) -> None:
        super().__init__(parent)
        self.manager = manager
        self.require_all = require_all
        self.combos: dict[str, QComboBox] = {}
        self.setWindowTitle(t("rule_set.title"))
        layout = QVBoxLayout(self)
        intro = QLabel(t("rule_set.intro" if require_all else "rule_set.intro_manage"), self)
        intro.setWordWrap(True)
        layout.addWidget(intro)

        body = QWidget(self)
        grid = QGridLayout(body)
        grid.setColumnStretch(1, 1)
        counts = manager.get_model_rule_counts()
        saved = manager.get_rule_set_map()
        rule_sets = [m for m in manager.get_all_models() if counts.get(manager.model_key(m))]
        for row, model in enumerate(models):
            combo = QComboBox(body)
            combo.addItem(t("rule_set.choose" if require_all else "rule_set.ask_again"), None)
            for name in rule_sets:
                combo.addItem(t("rule_set.option", name=name, count=counts[manager.model_key(name)]), name)
            combo.addItem(t("rule_set.no_filter"), "")
            current = saved.get(manager.model_key(model))
            if current is not None:
                combo.setCurrentIndex(max(0, combo.findData(current[1])))
            combo.currentIndexChanged.connect(lambda _i: self._sync_ok())
            grid.addWidget(QLabel(f"<b>{model}</b>", body), row, 0)
            grid.addWidget(combo, row, 1)
            self.combos[model] = combo
        grid.setRowStretch(len(self.combos), 1)
        scroll = QScrollArea(self)
        scroll.setWidgetResizable(True)
        scroll.setWidget(body)
        layout.addWidget(scroll, 1)

        self.buttons = QDialogButtonBox(self)
        self.btn_save = self.buttons.addButton(t("rule_set.save"), QDialogButtonBox.ButtonRole.AcceptRole)
        self.buttons.addButton(t("common.cancel"), QDialogButtonBox.ButtonRole.RejectRole)
        self.buttons.accepted.connect(self._save)
        self.buttons.rejected.connect(self.reject)
        layout.addWidget(self.buttons)
        self._sync_ok()
        apply_smart_dialog_geometry(self, ideal_w=620, ideal_h=180 + 44 * len(self.combos), min_w=460, min_h=230)

    def choices(self) -> dict[str, Optional[str]]:
        """Return model -> rule set ('' = never filter, None = not chosen)."""
        return {model: combo.currentData() for model, combo in self.combos.items()}

    def _sync_ok(self) -> None:
        self.btn_save.setEnabled(not self.require_all or None not in self.choices().values())

    def _save(self) -> None:
        ok, shared = self.manager.save_rule_set_map(self.choices())
        if not ok:
            QMessageBox.critical(self, self.windowTitle(), t("rule_set.save_failed"))
            return
        if not shared:
            QMessageBox.warning(self, self.windowTitle(), t("rule_set.saved_locally"))
        self.accept()


def confirm_rule_sets(
    parent: Optional[QWidget],
    models: Iterable[str],
    manager: Optional[BOMFilterManager] = None,
) -> bool:
    """Ask only about models without a known rule set. Return False when the user cancels."""
    manager = manager or get_bom_filter_manager()
    pending = manager.models_without_rule_set(models)
    if not pending:
        return True
    dlg = RuleSetConfirmDialog(pending, manager, parent)
    try:
        return dlg.exec() == QDialog.DialogCode.Accepted
    finally:
        dlg.deleteLater()


def manage_rule_sets(parent: Optional[QWidget], manager: BOMFilterManager) -> None:
    """Review or change the answers saved earlier."""
    models = sorted((name for name, _rule_set in manager.get_rule_set_map().values()), key=str.lower)
    if not models:
        QMessageBox.information(parent, t("rule_set.title"), t("rule_set.none_saved"))
        return
    dlg = RuleSetConfirmDialog(models, manager, parent, require_all=False)
    try:
        dlg.exec()
    finally:
        dlg.deleteLater()
