"""Tests for BOMFilterManager and dynamic ModelPruner integration."""

import tempfile
from pathlib import Path
import pytest

from src.core.bom_filter_manager import BOMFilterManager
from src.core.model_pruner import ModelPruner
from src.core.models import BOMNode, BOMTree


@pytest.fixture
def temp_filter_manager():
    """Create a BOMFilterManager with an isolated temporary database."""
    with tempfile.TemporaryDirectory() as tmp_dir:
        tmp_path = Path(tmp_dir)
        db_path = tmp_path / "test_ssbom_master.db"
        mgr = BOMFilterManager(base_dir=tmp_path, remote_db_path=db_path)
        yield mgr


class TestBOMFilterManager:
    """Test suite for BOMFilterManager operations."""

    def test_seeding_default_rules(self, temp_filter_manager):
        """Verify initial database creation seeds all 357 rules across 6 models."""
        models = temp_filter_manager.get_all_models()
        assert len(models) >= 6
        for m in ["Virgo", "Libra2", "Iris2024", "Sirius2", "Mebius", "Polaris"]:
            assert m in models

        virgo_rules = temp_filter_manager.get_rules_for_model("Virgo")
        assert len(virgo_rules) == 62

        iris_rules = temp_filter_manager.get_rules_for_model("Iris2024")
        assert len(iris_rules) == 134

    def test_add_update_delete_rule(self, temp_filter_manager):
        """Verify adding, updating, and deleting a rule for a model."""
        # Add rule for a new model
        rule_id = temp_filter_manager.add_rule(
            model_name="Mercury",
            item_name="COVER FRONT ASSY",
            match_mode="Full_name",
            part_code="302ABC1234",
            notes="Test rule",
        )
        assert rule_id > 0

        rules = temp_filter_manager.get_rules_for_model("Mercury")
        assert len(rules) == 1
        assert rules[0].item_name == "COVER FRONT ASSY"
        assert rules[0].part_code == "302ABC1234"

        # Update rule
        success = temp_filter_manager.update_rule(
            rule_id=rule_id,
            item_name="COVER FRONT ASSY MODIFIED",
            match_mode="Part_name",
            part_code="302XYZ9999",
            notes="Updated note",
        )
        assert success is True

        updated_rules = temp_filter_manager.get_rules_for_model("Mercury")
        assert len(updated_rules) == 1
        assert updated_rules[0].item_name == "COVER FRONT ASSY MODIFIED"
        assert updated_rules[0].match_mode == "Part_name"
        assert updated_rules[0].part_code == "302XYZ9999"

        # Delete rule
        del_success = temp_filter_manager.delete_rule(rule_id)
        assert del_success is True
        assert len(temp_filter_manager.get_rules_for_model("Mercury")) == 0

    def test_export_and_import_excel(self, temp_filter_manager, tmp_path):
        """Verify export to Excel and re-importing rules."""
        export_file = tmp_path / "test_export_bolocbom.xlsx"
        exported_path = temp_filter_manager.export_to_excel(export_file, model_name="Virgo")
        assert exported_path.exists()

        # Add a custom rule to a new model in DB
        temp_filter_manager.add_rule(
            model_name="CustomExcelModel",
            item_name="SPECIAL MOTOR",
            match_mode="Part_name",
            part_code="12345",
        )
        all_export = tmp_path / "all_rules.xlsx"
        temp_filter_manager.export_to_excel(all_export)
        assert all_export.exists()

        # Import into another clean manager
        clean_dir = tmp_path / "clean_mgr"
        clean_dir.mkdir()
        clean_db = clean_dir / "clean.db"
        clean_mgr = BOMFilterManager(base_dir=clean_dir, remote_db_path=clean_db)
        # Clear clean_mgr
        clean_mgr.delete_model("Virgo")
        assert len(clean_mgr.get_rules_for_model("Virgo")) == 0

        # Re-import from exported file
        imported_count = clean_mgr.import_from_excel(export_file)
        assert imported_count == 62
        assert len(clean_mgr.get_rules_for_model("Virgo")) == 62

    def test_reset_model_to_default(self, temp_filter_manager):
        """Verify resetting a modified model back to factory defaults."""
        # Add a dummy rule to Virgo
        temp_filter_manager.add_rule("Virgo", "DUMMY RULE", "Full_name")
        assert len(temp_filter_manager.get_rules_for_model("Virgo")) == 63

        # Reset Virgo
        reset_count = temp_filter_manager.reset_model_to_default("Virgo")
        assert reset_count == 62
        assert len(temp_filter_manager.get_rules_for_model("Virgo")) == 62

    def test_model_pruner_dynamic_integration(self, temp_filter_manager):
        """Verify ModelPruner utilizes rules added to BOMFilterManager."""
        # Add a custom rule for a new model 'Titan'
        temp_filter_manager.add_rule(
            model_name="Titan",
            item_name="TITAN COVER",
            match_mode="Full_name",
        )

        pruner = ModelPruner(filter_manager=temp_filter_manager)
        rules = pruner.get_rules_for_model("Titan")
        assert len(rules) == 1
        assert rules[0].item_name == "TITAN COVER"

        # Apply rule to prune tree
        root = BOMNode(level=1, item_id="ROOT", item_name="ROOT")
        leaf1 = BOMNode(level=2, item_id="T01", item_name="TITAN COVER", has_children=False)
        leaf2 = BOMNode(level=2, item_id="T02", item_name="KEEP ME", has_children=False)
        root.add_child(leaf1)
        root.add_child(leaf2)

        tree = BOMTree(roots=[root])
        pruned = pruner.prune_tree(tree, model_name="Titan")
        assert pruned.size() == 2
        assert pruned.roots[0].children[0].item_id == "T02"

    def test_save_and_get_tree_snapshot_roundtrip(self, temp_filter_manager):
        """Verify compressed BOMTree snapshot persistence, metadata map, and cascade delete."""
        root = BOMNode(level=0, item_id="110M01", item_name="MACHINE ROOT", has_children=True, quantity=1.0, revision="01")
        unit = BOMNode(level=2, item_id="302U01", item_name="LSU UNIT", has_children=True, quantity=1.0, revision="02")
        leaf_zero = BOMNode(level=3, item_id="302P00", item_name="ALT SPACER", has_children=False, quantity=0.0, revision="00")
        unit.add_child(leaf_zero)
        root.add_child(unit)
        tree = BOMTree(roots=[root], source_file="PLM_110M01.xlsx")

        assert temp_filter_manager.save_tree_snapshot("TitanSnap", tree, source_filename="PLM_110M01.xlsx")

        meta_map = temp_filter_manager.get_snapshot_metadata_map()
        assert "titansnap" in meta_map
        assert meta_map["titansnap"]["source_filename"] == "PLM_110M01.xlsx"
        assert meta_map["titansnap"]["node_count"] == 3

        loaded = temp_filter_manager.get_tree_snapshot("TitanSnap")
        assert loaded is not None
        assert loaded.size() == 3
        assert loaded.roots[0].item_id == "110M01"
        assert loaded.roots[0].children[0].children[0].quantity == 0.0
        assert loaded.metadata.get("snapshot_source_filename") == "PLM_110M01.xlsx"

        # Deleting model also deletes snapshot alongside rules
        temp_filter_manager.add_rule("TitanSnap", "LSU UNIT", "Full_name", "302U01")
        assert temp_filter_manager.delete_model("TitanSnap") is True
        assert temp_filter_manager.get_tree_snapshot("TitanSnap") is None

        # Standalone delete_tree_snapshot works cleanly too
        assert temp_filter_manager.save_tree_snapshot("SoloSnap", tree, "solo.xlsx")
        assert temp_filter_manager.delete_tree_snapshot("SoloSnap") is True
        assert temp_filter_manager.get_tree_snapshot("SoloSnap") is None

    def test_snapshot_table_migrated_on_legacy_db(self, tmp_path: Path):
        """Verify existing DBs missing bolocbom_tree_snapshots are migrated on startup."""
        import sqlite3

        legacy_db = tmp_path / "legacy_ssbom.db"
        with sqlite3.connect(legacy_db) as conn:
            conn.execute(
                """
                CREATE TABLE bolocbom_rules (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    model_name TEXT NOT NULL,
                    item_name TEXT,
                    match_mode TEXT DEFAULT 'Full_name',
                    part_code TEXT,
                    notes TEXT DEFAULT '',
                    is_active INTEGER DEFAULT 1,
                    created_at TEXT DEFAULT CURRENT_TIMESTAMP,
                    updated_at TEXT DEFAULT CURRENT_TIMESTAMP
                );
                """
            )
            conn.execute(
                "INSERT INTO bolocbom_rules (model_name, item_name, match_mode) VALUES ('LegacyModel', 'OLD ITEM', 'Full_name');"
            )
            conn.commit()

        mgr = BOMFilterManager(base_dir=tmp_path, remote_db_path=legacy_db)
        assert mgr.get_snapshot_metadata_map() == {}
        root = BOMNode(level=1, item_id="L100", item_name="LEGACY ASSY", has_children=False)
        assert mgr.save_tree_snapshot("LegacyModel", BOMTree(roots=[root]), "legacy.xlsx") is True
        loaded = mgr.get_tree_snapshot("LegacyModel")
        assert loaded is not None
        assert loaded.roots[0].item_id == "L100"
