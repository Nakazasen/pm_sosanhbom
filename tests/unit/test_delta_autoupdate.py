"""Unit tests for TIER 3 Delta CAS Auto-Update, NTFS Hardlinks, --wait-for-pid & Pruning."""

from __future__ import annotations

import json
import os
import sys
import zipfile
from pathlib import Path
from unittest.mock import patch

import pytest

from scripts.package_app import PackageBuilder
from scripts.update_launcher import (
    LauncherResolver,
    apply_pending_update_if_ready,
    parse_wait_for_pid_args,
    wait_for_process_exit,
)
from src.services.app_updates import AppUpdateError, AppUpdateManager
from src.services.update_delivery import DEFAULT_SMB_DISCOVERY_TIMEOUT, UpdateDeliveryService
from src.services.update_security import compute_file_sha256, link_or_copy_file, verify_manifest_integrity


def _populate_version_dir(apps_root: Path, version: str, files_map: dict[str, bytes]) -> Path:
    ver_dir = apps_root / version
    ver_dir.mkdir(parents=True, exist_ok=True)
    manifest_files = {}
    for rel, content in files_map.items():
        fp = ver_dir / rel
        fp.parent.mkdir(parents=True, exist_ok=True)
        fp.write_bytes(content)
        manifest_files[rel] = {
            "sha256": compute_file_sha256(fp),
            "size": len(content),
        }
    manifest = {
        "schema": 1,
        "kind": "application",
        "id": "SSBOM_Manager",
        "version": version,
        "min_app_version": "1.0.0",
        "database_schema": 1,
        "health_check": "--health-check",
        "entrypoint": "SSBOM_App.py",
        "files": manifest_files,
    }
    (ver_dir / "manifest.json").write_text(json.dumps(manifest, indent=2), encoding="utf-8")
    return ver_dir


def _write_current_pointer(install_root: Path, version: str) -> None:
    m_sha = compute_file_sha256(install_root / "apps" / version / "manifest.json")
    (install_root / "current.json").write_text(
        json.dumps(
            {
                "active_version": version,
                "entrypoint": f"apps/{version}/SSBOM_App.py",
                "manifest_sha256": m_sha,
            },
            indent=2,
        ),
        encoding="utf-8",
    )


class TestDeltaCASAutoUpdate:
    """Verify full Delta CAS update lifecycle matching TIER 3 rules."""

    def test_link_or_copy_uses_hardlink_and_falls_back_on_oserror(self, tmp_path: Path) -> None:
        src = tmp_path / "base" / "unchanged.bin"
        src.parent.mkdir(parents=True)
        src.write_bytes(b"X" * 4096)

        dst1 = tmp_path / "staged" / "unchanged.bin"
        used_link = link_or_copy_file(src, dst1)
        assert used_link is True
        assert dst1.read_bytes() == b"X" * 4096
        if os.name == "nt":
            assert dst1.stat().st_nlink >= 2

        dst2 = tmp_path / "staged2" / "unchanged.bin"
        with patch("src.services.update_security.os.link", side_effect=OSError("Cross-device link")):
            used_link2 = link_or_copy_file(src, dst2)
        assert used_link2 is False
        assert dst2.read_bytes() == b"X" * 4096

    def test_delta_creation_catalog_selection_single_verify_and_full_fallback(self, tmp_path: Path) -> None:
        health_py = (
            b"import sys\n"
            b"if '--health-check' in sys.argv:\n"
            b"    sys.exit(0)\n"
        )
        big_manual = b"HTML_MANUAL_" * 5000

        # Build repo-style v1.2.1 and v1.2.2 in build_root
        build_root = tmp_path / "repo"
        (build_root / "config").mkdir(parents=True)
        (build_root / "release.json").write_text(
            json.dumps({"schema": 1, "version": "1.2.2", "notes": "v1.2.2 delta release"}),
            encoding="utf-8",
        )
        _populate_version_dir(
            build_root / "apps",
            "1.2.1",
            {
                "SSBOM_App.py": health_py,
                "_internal/heavy_manual.html": big_manual,
                "_internal/code.pyc": b"OLD_CODE_V121",
            },
        )
        _populate_version_dir(
            build_root / "apps",
            "1.2.2",
            {
                "SSBOM_App.py": health_py,
                "_internal/heavy_manual.html": big_manual,
                "_internal/code.pyc": b"NEW_CODE_V122",
            },
        )

        builder = PackageBuilder(root_dir=build_root, version="1.2.2")
        builder.clean_and_prepare()
        full_pkg = builder.create_mpupdate_package(release_notes="v1.2.2 release", delta_from_versions=["1.2.1"])
        assert "1.2.1" in builder._last_deltas_map
        delta_meta = builder._last_deltas_map["1.2.1"]
        delta_pkg = build_root / "release_update" / delta_meta["package"]
        assert delta_pkg.is_file()
        assert delta_meta["changed_files"] == 1
        assert delta_pkg.stat().st_size < full_pkg.stat().st_size

        # Client machine starts at 1.2.1
        client_root = tmp_path / "client"
        _populate_version_dir(
            client_root / "apps",
            "1.2.1",
            {
                "SSBOM_App.py": health_py,
                "_internal/heavy_manual.html": big_manual,
                "_internal/code.pyc": b"OLD_CODE_V121",
            },
        )
        _write_current_pointer(client_root, "1.2.1")
        (client_root / "update_sources.default.json").write_text(
            json.dumps(
                {
                    "schema": 1,
                    "startup_check": True,
                    "sources": [{"type": "folder", "location": str(build_root / "release_update"), "enabled": True}],
                }
            ),
            encoding="utf-8",
        )

        # SMB discovery timeout enforced >= 3.5s
        delivery = UpdateDeliveryService(base_dir=client_root, current_version="1.2.1", source_timeout_sec=1.0)
        assert delivery.source_timeout_sec >= 3.5
        assert DEFAULT_SMB_DISCOVERY_TIMEOUT >= 3.5

        cand = delivery.check_for_updates()
        assert cand is not None
        assert cand.is_delta is True
        assert cand.package_name == delta_meta["package"]
        assert cand.fallback_package_name == full_pkg.name

        cached_delta = delivery.download_package(cand)
        mgr = AppUpdateManager(install_root=client_root)

        # Rule 3: verify_manifest_integrity runs strictly ONCE per install transition
        with patch("src.services.app_updates.verify_manifest_integrity", wraps=verify_manifest_integrity) as spy_ver:
            res = mgr.install_update_package(cached_delta)
            assert spy_ver.call_count == 1
        assert res["version"] == "1.2.2"
        assert (client_root / "apps" / "1.2.2" / "_internal" / "code.pyc").read_bytes() == b"NEW_CODE_V122"

        # Standalone activate_staged_update verifies integrity by default and rejects tampered staging
        tampered_dir = client_root / ".staging" / "1.2.3"
        tampered_dir.mkdir(parents=True)
        (tampered_dir / "SSBOM_App.py").write_bytes(b"TAMPERED")
        (tampered_dir / "manifest.json").write_text(
            json.dumps(
                {
                    "version": "1.2.3",
                    "entrypoint": "SSBOM_App.py",
                    "files": {"SSBOM_App.py": {"sha256": "0" * 64, "size": 8}},
                }
            ),
            encoding="utf-8",
        )
        with pytest.raises(AppUpdateError, match="Manifest integrity verification failed"):
            mgr.activate_staged_update("1.2.3")

        # Fallback test: corrupt base 1.2.1 on a fresh client -> delta fails, launcher/worker falls back to full
        fallback_client = tmp_path / "fallback_client"
        _populate_version_dir(
            fallback_client / "apps",
            "1.2.1",
            {
                "SSBOM_App.py": health_py,
                "_internal/heavy_manual.html": b"CORRUPTED_MANUAL",
                "_internal/code.pyc": b"OLD_CODE_V121",
            },
        )
        _write_current_pointer(fallback_client, "1.2.1")
        fb_delivery = UpdateDeliveryService(base_dir=fallback_client, current_version="1.2.1")
        with pytest.raises(AppUpdateError):
            AppUpdateManager(fallback_client).install_update_package(cached_delta)
        fb_pkg = fb_delivery.download_fallback_package(cand)
        fb_res = AppUpdateManager(fallback_client).install_update_package(fb_pkg)
        assert fb_res["version"] == "1.2.2"
        assert (fallback_client / "apps" / "1.2.2" / "_internal" / "heavy_manual.html").read_bytes() == big_manual

    def test_launcher_wait_for_pid_pending_promote_and_async_pruning(self, tmp_path: Path) -> None:
        wait_pid, rem = parse_wait_for_pid_args(["--wait-for-pid", "999999", "--debug"])
        assert wait_pid == 999999
        assert rem == ["--debug"]
        assert wait_for_process_exit(999999, timeout_sec=0.5) is True

        repo_root = tmp_path / "repo"
        (repo_root / "apps").mkdir(parents=True)
        _populate_version_dir(repo_root / "apps", "1.2.1", {"SSBOM_App.py": b"print('v1')"})
        _populate_version_dir(repo_root / "apps", "1.2.2", {"SSBOM_App.py": b"print('v2')"})
        builder = PackageBuilder(root_dir=repo_root, version="1.2.2")
        builder.clean_and_prepare()
        builder.create_mpupdate_package(release_notes="v2", delta_from_versions=["1.2.1"])

        client = tmp_path / "client"
        _populate_version_dir(client / "apps", "1.2.1", {"SSBOM_App.py": b"print('v1')"})
        _populate_version_dir(client / "apps", "1.1.0", {"SSBOM_App.py": b"print('old')"})
        _write_current_pointer(client, "1.2.1")
        (client / "update_sources.default.json").write_text(
            json.dumps(
                {
                    "schema": 1,
                    "sources": [{"type": "folder", "location": str(repo_root / "release_update"), "enabled": True}],
                }
            ),
            encoding="utf-8",
        )

        delivery = UpdateDeliveryService(base_dir=client, current_version="1.2.1")
        cand = delivery.check_for_updates()
        assert cand is not None
        cached = delivery.download_package(cand)
        delivery.write_pending_update_marker(cand, cached)

        # Launcher auto-promotes pending_update.json on startup before launching
        assert apply_pending_update_if_ready(client) is True
        entry_path, active_ver = LauncherResolver(client).resolve()
        assert active_ver == "1.2.2"
        assert entry_path == (client / "apps" / "1.2.2" / "SSBOM_App.py").resolve()
        assert not (client / ".updates" / "pending_update.json").exists()

        # Rule 4: prune_old_versions drops 1.1.0 while keeping active 1.2.2 & previous 1.2.1
        summary = AppUpdateManager(client).prune_old_versions()
        assert summary["removed_apps"] == 1
        assert not (client / "apps" / "1.1.0").exists()
        assert (client / "apps" / "1.2.1").is_dir()
        assert (client / "apps" / "1.2.2").is_dir()
