"""A machine model without its own rules is asked about once, saved for everyone, and never guessed."""

from __future__ import annotations

from pathlib import Path

import pytest
from PyQt6.QtWidgets import QApplication, QDialog

from src.core.bom_filter_manager import BOMFilterManager
from src.core.model_pruner import ModelPruner
from src.gui.rule_set_confirm_dialog import RuleSetConfirmDialog, confirm_rule_sets


@pytest.fixture(scope="module")
def qapp() -> QApplication:
    return QApplication.instance() or QApplication([])


@pytest.fixture
def shared_db(tmp_path: Path) -> Path:
    return tmp_path / "nas" / "ssbom_master.db"


@pytest.fixture
def manager(tmp_path: Path, shared_db: Path) -> BOMFilterManager:
    shared_db.parent.mkdir()
    mgr = BOMFilterManager(tmp_path / "pc1", shared_db)
    mgr.add_rule("IrisPRITER", "PRINTER UNIT")
    return mgr


def _answer(monkeypatch: pytest.MonkeyPatch, asked: list[list[str]], **answers: str) -> None:
    """Simulate the user choosing and pressing Save."""

    def _exec(self: RuleSetConfirmDialog) -> int:
        asked.append(list(self.combos))
        assert not self.btn_save.isEnabled(), "nothing may be preselected"
        for model, combo in self.combos.items():
            combo.setCurrentIndex(combo.findData(answers[model]))
        assert self.btn_save.isEnabled()
        self._save()
        return self.result()

    monkeypatch.setattr(RuleSetConfirmDialog, "exec", _exec)


@pytest.mark.parametrize("model", ["Iris2024print", "VIRGO2", "PolarisNext", "Libra235ppm", "Sirius2(21ppm)"])
def test_similar_names_are_never_guessed(manager: BOMFilterManager, model: str) -> None:
    assert ModelPruner(filter_manager=manager).get_rules_for_model(model) == []
    assert manager.models_without_rule_set([model]) == [model]


def test_models_with_own_rules_are_not_asked(manager: BOMFilterManager) -> None:
    assert manager.models_without_rule_set(["Virgo", "iris 2024", "IrisPRITER", "", "Unknown"]) == []


def test_asked_once_then_known_on_every_pc(
    qapp: QApplication, manager: BOMFilterManager, shared_db: Path, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    asked: list[list[str]] = []
    _answer(monkeypatch, asked, Iris2024print="IrisPRITER", VIRGO2="Virgo")
    models = ["Iris2024print", "Virgo", "VIRGO2", "iris2024 PRINT"]
    assert confirm_rule_sets(None, models, manager)
    assert confirm_rule_sets(None, models, manager)
    colleague = BOMFilterManager(tmp_path / "pc2", shared_db)
    assert confirm_rule_sets(None, models, colleague)
    assert asked == [["Iris2024print", "VIRGO2"]]

    rules = ModelPruner(filter_manager=colleague).get_rules_for_model("Iris2024print")
    assert [r.item_name for r in rules] == ["PRINTER UNIT"]


def test_cancel_saves_nothing(
    qapp: QApplication, manager: BOMFilterManager, monkeypatch: pytest.MonkeyPatch
) -> None:
    monkeypatch.setattr(RuleSetConfirmDialog, "exec", lambda self: QDialog.DialogCode.Rejected)
    assert not confirm_rule_sets(None, ["VIRGO2"], manager)
    assert manager.get_rule_set_map() == {}


def test_no_filter_answer_is_remembered(manager: BOMFilterManager) -> None:
    assert manager.save_rule_set_map({"6thA3": ""})[0]
    assert manager.models_without_rule_set(["6thA3"]) == []
    assert manager.is_filter_disabled("6thA3")
    assert ModelPruner(filter_manager=manager).get_rules_for_model("6thA3") == []


def test_own_rules_win_and_a_deleted_rule_set_is_asked_again(manager: BOMFilterManager) -> None:
    manager.save_rule_set_map({"VIRGO2": "Virgo", "Iris2024print": "IrisPRITER"})
    manager.add_rule("VIRGO2", "OWN RULE")
    assert [r.item_name for r in manager.get_model_rules_for_pruner("VIRGO2")] == ["OWN RULE"]
    manager.delete_model("IrisPRITER")
    assert manager.models_without_rule_set(["Iris2024print", "VIRGO2"]) == ["Iris2024print"]


def test_saved_answer_can_be_changed_or_forgotten(qapp: QApplication, manager: BOMFilterManager) -> None:
    manager.save_rule_set_map({"VIRGO2": "Virgo"})
    dlg = RuleSetConfirmDialog(["VIRGO2"], manager, require_all=False)
    assert dlg.choices() == {"VIRGO2": "Virgo"}
    dlg.combos["VIRGO2"].setCurrentIndex(0)
    dlg._save()
    assert manager.models_without_rule_set(["VIRGO2"]) == ["VIRGO2"]
