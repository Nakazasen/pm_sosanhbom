"""Unit tests for MemberDatabaseManager (SQLite persistence & offline caching)."""

from __future__ import annotations

from pathlib import Path
import pytest

from src.core.member_database import MemberDatabaseManager, MemberRecord


class TestMemberDatabaseManager:
    """Test suite for MemberDatabaseManager CRUD and seeding."""

    def test_initialize_and_seed_defaults(self, tmp_path: Path) -> None:
        """Verify that a newly created DB is seeded with 38 canonical engineers."""
        local_dir = tmp_path / "app"
        remote_file = tmp_path / "remote" / "ssbom_master.db"

        mgr = MemberDatabaseManager(base_dir=local_dir, remote_db_path=remote_file)

        members = mgr.get_members()
        assert len(members) == 38

        # Check departments
        depts = mgr.get_departments()
        assert "Cơ 1" in depts
        assert "Cơ 2" in depts
        assert "Cơ 3" in depts

        # Check Son_mecha1
        son = next((m for m in members if m.account_id == "Son_mecha1"), None)
        assert son is not None
        assert son.department == "Cơ 1"
        assert son.is_active is True

    def test_add_update_delete_member(self, tmp_path: Path) -> None:
        """Test full CRUD operations on member records."""
        mgr = MemberDatabaseManager(base_dir=tmp_path / "app", remote_db_path=tmp_path / "remote.db")

        # 1. Add new member
        new_eng = MemberRecord(
            account_id="Vinh_mecha_lead",
            full_name="Bùi Đức Vinh",
            department="Cơ 1",
            default_sub_unit="DRUM",
            is_active=True,
            notes="Leader dự án",
        )
        ok, msg = mgr.add_member(new_eng)
        assert ok is True, msg

        # Duplicate account_id must fail
        ok_dup, _ = mgr.add_member(new_eng)
        assert ok_dup is False

        # Verify added
        members = mgr.get_members(department="Cơ 1")
        vinh = next((m for m in members if m.account_id == "Vinh_mecha_lead"), None)
        assert vinh is not None
        assert vinh.full_name == "Bùi Đức Vinh"
        assert vinh.default_sub_unit == "DRUM"

        # 2. Update member (test multi-subunits and account_id modification)
        vinh.default_sub_unit = "LSU, DRUM"
        vinh.notes = "Chuyển sang LSU, DRUM"
        # Test modifying account_id
        vinh.account_id = "Vinh_mecha_lead_v2"
        ok_up, msg_up = mgr.update_member(vinh)
        assert ok_up is True, msg_up

        members_after = mgr.get_members(department="Cơ 1")
        vinh_after = next((m for m in members_after if m.account_id == "Vinh_mecha_lead_v2"), None)
        assert vinh_after is not None
        assert vinh_after.default_sub_unit == "LSU, DRUM"
        assert vinh_after.notes == "Chuyển sang LSU, DRUM"

        # Check collision prevention: attempting to rename to an existing member should fail
        vinh_after.account_id = "Son_mecha1"
        ok_coll, msg_coll = mgr.update_member(vinh_after)
        assert ok_coll is False
        assert "trùng" in msg_coll.lower()

        # 3. Delete member
        ok_del, msg_del = mgr.delete_member("Vinh_mecha_lead_v2", member_id=vinh_after.id)
        assert ok_del is True, msg_del

        members_final = mgr.get_members(department="Cơ 1")
        assert not any(m.account_id == "Vinh_mecha_lead_v2" for m in members_final)

    def test_offline_fallback_when_remote_unavailable(self, tmp_path: Path) -> None:
        """Verify fallback to local cache when remote UNC is not accessible."""
        non_existent_remote = Path(r"\\non_existent_server_999\data\ssbom_master.db")
        local_base = tmp_path / "client_app"

        mgr = MemberDatabaseManager(base_dir=local_base, remote_db_path=non_existent_remote)

        # Must fall back to local cache gracefully
        members = mgr.get_members()
        assert len(members) == 38
        active_path, is_remote = mgr.get_active_db_path()
        assert is_remote is False
        assert active_path == mgr.local_cache_path

    def test_get_members_for_machine(self, tmp_path: Path) -> None:
        """Verify querying members by assigned machine names."""
        mgr = MemberDatabaseManager(base_dir=tmp_path / "app", remote_db_path=tmp_path / "remote.db")

        # Update member with multiple machines
        son = next(m for m in mgr.get_members() if m.account_id == "Son_mecha1")
        son.machine_names = "Virgo, Iris 2024, 6th Next"
        ok, msg = mgr.update_member(son)
        assert ok is True

        # Add another member
        mgr.add_member(
            MemberRecord(
                account_id="Hung_mecha1_test",
                full_name="Nguyễn Văn Hùng",
                department="Cơ 1",
                machine_names="Virgo, Polaris",
            )
        )

        # Query for Virgo -> Both should match
        virgo_members = mgr.get_members_for_machine("Virgo")
        virgo_ids = {m.account_id for m in virgo_members}
        assert "Son_mecha1" in virgo_ids
        assert "Hung_mecha1_test" in virgo_ids

        # Query for Iris 2024 -> Only Son matches
        iris_members = mgr.get_members_for_machine("Iris 2024")
        assert len(iris_members) == 1
        assert iris_members[0].account_id == "Son_mecha1"

        # Query for Polaris -> Only Hung matches
        polaris_members = mgr.get_members_for_machine("polaris")
        assert len(polaris_members) == 1
        assert polaris_members[0].account_id == "Hung_mecha1_test"

        # Query for nonexistent machine -> None matches
        none_members = mgr.get_members_for_machine("UnknownMachine")
        assert len(none_members) == 0

    def test_update_members_batch(self, tmp_path: Path) -> None:
        """Verify updating multiple members in a single atomic batch transaction."""
        mgr = MemberDatabaseManager(base_dir=tmp_path / "app", remote_db_path=tmp_path / "remote.db")
        members = mgr.get_members()[:5]
        assert len(members) == 5

        for i, m in enumerate(members):
            m.department = "Cơ 2"
            m.machine_names = f"Leo PRT, Leo MFP, Leo {i}"
            m.notes = f"Batch updated {i}"

        count, errors = mgr.update_members_batch(members)
        assert count == 5
        assert len(errors) == 0

        # Verify in DB
        reloaded = mgr.get_members()
        for i, m in enumerate(members):
            found = next((x for x in reloaded if x.account_id == m.account_id), None)
            assert found is not None
            assert found.department == "Cơ 2"
            assert "Leo PRT" in found.machine_names
            assert f"Batch updated {i}" in found.notes

