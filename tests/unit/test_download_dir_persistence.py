"""Unit tests for BOM Download Destination Directory Persistence across app launches.

Validates:
1. Per-model directory persistence in config/settings.json.
2. Graceful fail-safe fallback when persisted directory does not exist (e.g. offline LAN share).
3. Whitespace & case-insensitive normalization for model names (e.g. 'Iris 2024' vs 'Iris2024').
4. Preservation of all other settings keys during save operations.
5. Dialog behavior: initial load, model switching, browsing, manual edit, and download trigger.
"""

from __future__ import annotations

import json
import os
from pathlib import Path
from unittest.mock import patch

import pytest

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from PyQt6.QtWidgets import QApplication

from src.gui.plm_download_dialog import (
    PLMDownloadDialog,
    get_persisted_download_dir,
    normalize_model_key,
    save_persisted_download_dir,
)
from src.gui.settings_dialog import SettingsDialog


class TestDownloadDirPersistence:
    """Test persistence logic and fail-safe handling."""

    def test_normalize_model_key(self) -> None:
        assert normalize_model_key("Iris 2024") == "IRIS2024"
        assert normalize_model_key("  Iris2024  ") == "IRIS2024"
        assert normalize_model_key("Virgo") == "VIRGO"
        assert normalize_model_key("") == ""
        assert normalize_model_key(None) == ""

    def test_save_and_get_persisted_download_dir(self, tmp_path: Path) -> None:
        cfg_file = tmp_path / "settings.json"
        # Seed initial settings
        initial_data = {
            "theme": "dark",
            "paths": {
                "shared_db_path": r"\\fstvn01\db.sqlite",
            },
        }
        with open(cfg_file, "w", encoding="utf-8") as fp:
            json.dump(initial_data, fp)

        model_dir_virgo = tmp_path / "Virgo_Downloads"
        model_dir_virgo.mkdir()

        # Save for Virgo
        save_persisted_download_dir("Virgo", model_dir_virgo, config_path=cfg_file)

        # Verify saved in file
        with open(cfg_file, "r", encoding="utf-8") as fp:
            saved_data = json.load(fp)

        assert saved_data["theme"] == "dark"
        assert saved_data["paths"]["shared_db_path"] == r"\\fstvn01\db.sqlite"
        assert saved_data["paths"]["last_download_dir"] == str(model_dir_virgo)
        assert saved_data["paths"]["last_download_dirs_by_model"]["Virgo"] == str(model_dir_virgo)

        # Retrieve for Virgo
        retrieved = get_persisted_download_dir(
            model_name="Virgo",
            fallback_dir=tmp_path / "Fallback",
            config_path=cfg_file,
        )
        assert retrieved == model_dir_virgo

    def test_whitespace_normalization_in_lookup(self, tmp_path: Path) -> None:
        cfg_file = tmp_path / "settings.json"
        iris_dir = tmp_path / "Iris_Downloads"
        iris_dir.mkdir()

        # Save with "Iris 2024"
        save_persisted_download_dir("Iris 2024", iris_dir, config_path=cfg_file)

        # Query with "Iris2024" without space
        retrieved1 = get_persisted_download_dir(
            model_name="Iris2024",
            fallback_dir=tmp_path / "Fallback",
            config_path=cfg_file,
        )
        assert retrieved1 == iris_dir

        # Query with "iris 2024" lowercase
        retrieved2 = get_persisted_download_dir(
            model_name="iris 2024",
            fallback_dir=tmp_path / "Fallback",
            config_path=cfg_file,
        )
        assert retrieved2 == iris_dir

    def test_fallback_when_persisted_dir_missing(self, tmp_path: Path) -> None:
        cfg_file = tmp_path / "settings.json"
        non_existent_dir = tmp_path / "Offline_LAN_Folder"
        fallback_dir = tmp_path / "Local_Default"
        fallback_dir.mkdir()

        # Save non-existent path
        data = {
            "paths": {
                "last_download_dirs_by_model": {"Virgo": str(non_existent_dir)},
                "last_download_dir": str(non_existent_dir),
            }
        }
        with open(cfg_file, "w", encoding="utf-8") as fp:
            json.dump(data, fp)

        # Should fail-safe fall back to fallback_dir because non_existent_dir does not exist
        retrieved = get_persisted_download_dir(
            model_name="Virgo",
            fallback_dir=fallback_dir,
            config_path=cfg_file,
        )
        assert retrieved == fallback_dir

    def test_global_fallback_when_model_not_saved(self, tmp_path: Path) -> None:
        cfg_file = tmp_path / "settings.json"
        global_dir = tmp_path / "Global_Downloads"
        global_dir.mkdir()

        data = {
            "paths": {
                "last_download_dirs_by_model": {},
                "last_download_dir": str(global_dir),
            }
        }
        with open(cfg_file, "w", encoding="utf-8") as fp:
            json.dump(data, fp)

        # Query for model that has no per-model entry
        retrieved = get_persisted_download_dir(
            model_name="UnseenModel",
            fallback_dir=tmp_path / "Fallback",
            config_path=cfg_file,
        )
        assert retrieved == global_dir

    def test_deleted_model_dir_falls_back_to_global_last_before_default(self, tmp_path: Path) -> None:
        cfg_file = tmp_path / "settings.json"
        deleted_model_dir = tmp_path / "Deleted_Virgo_Folder"
        global_dir = tmp_path / "Global_Last_Valid"
        global_dir.mkdir()
        fallback_dir = tmp_path / "Default_Fallback"
        fallback_dir.mkdir()

        data = {
            "paths": {
                "last_download_dirs_by_model": {"Virgo": str(deleted_model_dir)},
                "last_download_dir": str(global_dir),
            }
        }
        cfg_file.write_text(json.dumps(data), encoding="utf-8")

        retrieved = get_persisted_download_dir(
            model_name="Virgo",
            fallback_dir=fallback_dir,
            config_path=cfg_file,
        )
        assert retrieved == global_dir


class TestPLMDownloadDialogPersistenceUI:
    """Test dialog UI integration with destination persistence."""

    def test_dialog_initial_load_from_config(self, qapp: QApplication, tmp_path: Path) -> None:
        """Single Source of Truth: project default_dir is followed by default; standalone mode uses persisted dir."""
        cfg_file = tmp_path / "settings.json"
        virgo_saved_dir = tmp_path / "Virgo_Saved"
        virgo_saved_dir.mkdir()
        project_dir = tmp_path / "ActiveProject"
        project_dir.mkdir()

        data = {
            "paths": {
                "last_download_dirs_by_model": {"Virgo": str(virgo_saved_dir)},
                "last_download_dir": str(virgo_saved_dir),
            }
        }
        with open(cfg_file, "w", encoding="utf-8") as fp:
            json.dump(data, fp)

        # 1. Opened with explicit project default_dir -> follows project folder (read-only)
        dlg = PLMDownloadDialog(
            default_dir=project_dir,
            initial_model="Virgo",
            config_path=cfg_file,
        )
        try:
            assert dlg.rb_dest_project.isChecked() is True
            assert dlg.edit_dest.isReadOnly() is True
            assert dlg.btn_browse.isEnabled() is False
            assert dlg.dest_dir == project_dir
            assert dlg.edit_dest.text() == str(project_dir)

            # Toggling to standalone/custom override loads persisted per-model dir & unlocks picker
            dlg.rb_dest_custom.setChecked(True)
            assert dlg.edit_dest.isReadOnly() is False
            assert dlg.btn_browse.isEnabled() is True
            assert dlg.dest_dir == virgo_saved_dir
            assert dlg.edit_dest.text() == str(virgo_saved_dir)

            # Toggling back to project mode restores active project dir
            dlg.rb_dest_project.setChecked(True)
            assert dlg.edit_dest.isReadOnly() is True
            assert dlg.dest_dir == project_dir
        finally:
            dlg.close()
            dlg.deleteLater()
            qapp.processEvents()

        # 2. Opened standalone (default_dir=None) -> defaults to custom mode and loads persisted dir
        dlg_standalone = PLMDownloadDialog(
            default_dir=None,
            initial_model="Virgo",
            config_path=cfg_file,
        )
        try:
            assert dlg_standalone.rb_dest_custom.isChecked() is True
            assert dlg_standalone.dest_dir == virgo_saved_dir
            assert dlg_standalone.edit_dest.text() == str(virgo_saved_dir)
        finally:
            dlg_standalone.close()
            dlg_standalone.deleteLater()
            qapp.processEvents()

    def test_dialog_model_switch_loads_persisted_dir(self, qapp: QApplication, tmp_path: Path) -> None:
        cfg_file = tmp_path / "settings.json"
        project_dir = tmp_path / "ActiveProject"
        project_dir.mkdir()
        virgo_dir = tmp_path / "Virgo_Dir"
        virgo_dir.mkdir()
        polaris_dir = tmp_path / "Polaris_Dir"
        polaris_dir.mkdir()

        data = {
            "paths": {
                "last_download_dirs_by_model": {
                    "Virgo": str(virgo_dir),
                    "PolarisNext": str(polaris_dir),
                },
                "last_download_dir": str(virgo_dir),
            }
        }
        with open(cfg_file, "w", encoding="utf-8") as fp:
            json.dump(data, fp)

        dlg = PLMDownloadDialog(
            default_dir=project_dir,
            initial_model="Virgo",
            config_path=cfg_file,
        )
        try:
            idx = dlg.combo_model.findText("PolarisNext")
            if idx < 0:
                dlg.combo_model.addItem("PolarisNext")
                idx = dlg.combo_model.findText("PolarisNext")

            # In project mode, switching model MUST NOT override active project destination
            dlg.combo_model.setCurrentIndex(idx)
            assert dlg.dest_dir == project_dir

            # In custom/standalone mode (before user manually overrides dest), model switch loads persisted dir
            dlg.combo_model.setCurrentIndex(0)
            dlg.rb_dest_custom.setChecked(True)
            assert dlg.dest_dir == virgo_dir

            dlg.combo_model.setCurrentIndex(idx)
            assert dlg.dest_dir == polaris_dir
            assert dlg.edit_dest.text() == str(polaris_dir)
        finally:
            dlg.close()
            dlg.deleteLater()
            qapp.processEvents()

    def test_browse_dest_dir_saves_to_config(self, qapp: QApplication, tmp_path: Path) -> None:
        cfg_file = tmp_path / "settings.json"
        new_browse_dir = tmp_path / "New_Custom_Folder"
        new_browse_dir.mkdir()

        dlg = PLMDownloadDialog(
            default_dir=tmp_path / "DefaultVirgo",
            initial_model="Virgo",
            config_path=cfg_file,
        )
        try:
            with patch(
                "PyQt6.QtWidgets.QFileDialog.getExistingDirectory",
                return_value=str(new_browse_dir),
            ):
                dlg._browse_dest_dir()

            assert dlg.dest_dir == new_browse_dir
            assert dlg.edit_dest.text() == str(new_browse_dir)

            # Check config file was updated
            with open(cfg_file, "r", encoding="utf-8") as fp:
                saved = json.load(fp)
            assert saved["paths"]["last_download_dirs_by_model"]["Virgo"] == str(new_browse_dir)
            assert saved["paths"]["last_download_dir"] == str(new_browse_dir)
        finally:
            dlg.close()
            dlg.deleteLater()
            qapp.processEvents()

    def test_settings_dialog_preserves_download_dirs(self, qapp: QApplication, tmp_path: Path) -> None:
        cfg_file = tmp_path / "settings.json"
        virgo_dir = tmp_path / "Virgo_Dir"
        virgo_dir.mkdir()

        initial_config = {
            "theme": "dark",
            "paths": {
                "base_dir": str(tmp_path),
                "last_download_dirs_by_model": {"Virgo": str(virgo_dir)},
                "last_download_dir": str(virgo_dir),
            },
        }
        with open(cfg_file, "w", encoding="utf-8") as fp:
            json.dump(initial_config, fp)

        settings_dlg = SettingsDialog(config_path=cfg_file)
        try:
            # Emulate user clicking Save in Settings Dialog
            settings_dlg.save_and_close()

            with open(cfg_file, "r", encoding="utf-8") as fp:
                saved = json.load(fp)

            # Check that last_download_dirs_by_model was NOT overwritten or wiped out
            assert "last_download_dirs_by_model" in saved["paths"]
            assert saved["paths"]["last_download_dirs_by_model"]["Virgo"] == str(virgo_dir)
            assert saved["paths"]["last_download_dir"] == str(virgo_dir)
        finally:
            settings_dlg.close()
            settings_dlg.deleteLater()
            qapp.processEvents()
