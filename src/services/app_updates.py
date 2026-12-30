"""Application Update Staging, Verification, Health-Check, Activation, and Async Pruning Manager.

Strictly follows HASH_ONLY_LAN + TIER 3 Desktop Delta Auto-Update Rules:
- Supports full .mpupdate and differential .mpdelta archives (delta_meta.json).
- Uses NTFS hardlinks (os.link -> shutil.copy2 fallback) for unchanged base files.
- Verifies manifest integrity (SHA-256 + size) strictly ONCE in .staging/<version> before
  atomic promotion to apps/<version>; standalone activate_staged_update() defaults verify=True.
- Defers heavy old version/backup/download pruning to background daemon thread after restart.
"""

from __future__ import annotations

import json
import logging
import os
import shutil
import subprocess
import sys
import tempfile
import threading
import zipfile
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Dict, List, Optional, Set, Tuple

from src.services.update_delivery import is_version_greater, parse_version_tuple
from src.services.update_security import (
    SafeArchiveExtractor,
    UpdateSecurityError,
    compute_file_sha256,
    is_disk_full_error,
    is_safe_relative_path,
    link_or_copy_file,
    verify_manifest_integrity,
)
from src.ui.i18n import t

logger = logging.getLogger("app_updates")


class AppUpdateError(Exception):
    """Raised when an error occurs during update installation or activation."""
    pass


class AppUpdateManager:
    """Manages installation, delta staging, single-pass verification, health-checking, activation, and rollback."""

    def __init__(self, install_root: Path) -> None:
        self.install_root = Path(install_root).resolve()
        self.staging_dir = self.install_root / ".staging"
        self.apps_dir = self.install_root / "apps"
        self.backups_dir = self.install_root / "backups"
        self.downloads_dir = self.install_root / ".updates" / "downloads"
        self.current_json_path = self.install_root / "current.json"
        self.previous_json_path = self.install_root / "previous.json"
        self.release_json_path = self.install_root / "release.json"

    def get_current_state(self) -> Dict[str, Any]:
        """Read current.json pointer if exists, else return default state."""
        if self.current_json_path.is_file():
            try:
                with open(self.current_json_path, "r", encoding="utf-8") as fp:
                    data = json.load(fp)
                    if isinstance(data, dict):
                        return data
            except Exception as exc:
                logger.error("Failed to read current.json: %s", exc)

        if self.release_json_path.is_file():
            try:
                with open(self.release_json_path, "r", encoding="utf-8") as fp:
                    data = json.load(fp)
                    if isinstance(data, dict):
                        return {
                            "active_version": data.get("version", "1.0.0"),
                            "entrypoint": "src/gui/app.py",
                            "manifest_sha256": "",
                        }
            except Exception as exc:
                logger.warning("Failed to read release.json (%s): %s", self.release_json_path, exc)

        return {"active_version": "1.0.0", "entrypoint": "src/gui/app.py", "manifest_sha256": ""}

    def get_active_version(self) -> str:
        """Get string representation of the currently active version."""
        return str(self.get_current_state().get("active_version", "1.0.0"))

    def clean_staging_cache(self) -> None:
        """Synchronously clean temporary .staging directories."""
        if self.staging_dir.is_dir():
            for child in list(self.staging_dir.iterdir()):
                try:
                    if child.is_dir():
                        shutil.rmtree(child, ignore_errors=True)
                    else:
                        child.unlink(missing_ok=True)
                except OSError:
                    pass

    def install_update_package(
        self,
        package_path: Path,
        allow_same_version: bool = False,
    ) -> Dict[str, Any]:
        """Execute full fail-closed update lifecycle for .mpdelta or .mpupdate packages."""
        pkg = Path(package_path).resolve()
        if not pkg.is_file():
            raise FileNotFoundError(f"Update package not found: {pkg}")

        current_ver = self.get_active_version()
        is_delta_pkg = False
        delta_base_version = ""
        delta_files_set: set[str] = set()

        # Step 1: Open archive & validate manifest.json (+ delta_meta.json if delta)
        try:
            with zipfile.ZipFile(pkg, "r") as zf:
                namelist = zf.namelist()
                if "manifest.json" not in namelist:
                    raise AppUpdateError("Package is missing 'manifest.json' at root.")
                with zf.open("manifest.json") as mf:
                    manifest_data = json.loads(mf.read().decode("utf-8"))

                manifest_files = manifest_data.get("files", {})
                if not isinstance(manifest_files, dict):
                    raise AppUpdateError("Manifest 'files' field must be a dictionary.")

                manifest_keys = [k.replace("\\", "/") for k in manifest_files.keys()]
                manifest_keys_set = set(manifest_keys)

                if "delta_meta.json" in namelist:
                    is_delta_pkg = True
                    with zf.open("delta_meta.json") as dmf:
                        delta_meta = json.loads(dmf.read().decode("utf-8"))
                    if not isinstance(delta_meta, dict) or delta_meta.get("package_type") != "delta":
                        raise AppUpdateError("Invalid delta_meta.json in delta update package.")
                    delta_base_version = str(delta_meta.get("base_version") or "").strip()
                    raw_delta_files = delta_meta.get("delta_files")
                    if not delta_base_version or not isinstance(raw_delta_files, list):
                        raise AppUpdateError("Delta package missing valid 'base_version' or 'delta_files'.")
                    for df in raw_delta_files:
                        if not isinstance(df, str) or not is_safe_relative_path(df):
                            raise AppUpdateError(f"Unsafe path in delta_files: '{df}'")
                        norm_df = df.replace("\\", "/")
                        if norm_df not in manifest_keys_set:
                            raise AppUpdateError(
                                f"Delta file '{norm_df}' is not declared in target manifest.json."
                            )
                        delta_files_set.add(norm_df)

                    base_app_dir = self.apps_dir / delta_base_version
                    if not (base_app_dir / "manifest.json").is_file():
                        raise AppUpdateError(
                            f"Delta base version '{delta_base_version}' is not installed at {base_app_dir}."
                        )

                    archive_non_dirs = [
                        m.filename.replace("\\", "/")
                        for m in zf.infolist()
                        if not m.is_dir() and m.filename not in ("manifest.json", "delta_meta.json")
                    ]
                    archive_set = set(archive_non_dirs)
                    for df in delta_files_set:
                        if df not in archive_set:
                            raise AppUpdateError(f"Delta archive missing declared delta file: '{df}'")
                    for a_file in archive_non_dirs:
                        if a_file not in delta_files_set:
                            raise AppUpdateError(f"Delta archive contains undeclared extra file: '{a_file}'")
                else:
                    archive_non_dirs = [
                        m.filename.replace("\\", "/")
                        for m in zf.infolist()
                        if not m.is_dir() and m.filename != "manifest.json"
                    ]
                    archive_set = set(archive_non_dirs)
                    for k in manifest_keys:
                        if k not in archive_set:
                            raise AppUpdateError(f"Archive missing declared file from manifest: '{k}'")
                    for a_file in archive_non_dirs:
                        if a_file not in manifest_keys_set:
                            raise AppUpdateError(f"Archive contains undeclared extra file: '{a_file}'")
        except Exception as exc:
            if isinstance(exc, AppUpdateError):
                raise
            raise AppUpdateError(f"Cannot read or validate manifest from update archive: {exc}") from exc

        target_version = manifest_data.get("version")
        if not target_version or not isinstance(target_version, str):
            raise AppUpdateError("Manifest does not specify target version.")

        if not allow_same_version and not is_version_greater(target_version, current_ver):
            raise AppUpdateError(
                f"Target update version ({target_version}) is not newer than current ({current_ver})."
            )

        min_app_ver = manifest_data.get("min_app_version")
        if min_app_ver and parse_version_tuple(current_ver) < parse_version_tuple(str(min_app_ver)):
            raise AppUpdateError(
                f"Current app version {current_ver} is lower than required minimum {min_app_ver}."
            )

        entrypoint = manifest_data.get("entrypoint", "SSBOM_App.py")
        if not is_safe_relative_path(entrypoint):
            raise AppUpdateError(f"Unsafe entrypoint specified in manifest: '{entrypoint}'")

        # Step 2: Stage into .staging/<target_version> using NTFS hardlinks for unchanged files
        self.staging_dir.mkdir(parents=True, exist_ok=True)
        staged_target = self.staging_dir / target_version
        if staged_target.exists():
            shutil.rmtree(staged_target, ignore_errors=True)
        staged_target.mkdir(parents=True, exist_ok=True)

        if is_delta_pkg:
            base_app_dir = (self.apps_dir / delta_base_version).resolve()
            hardlinked_count = 0
            copied_count = 0
            try:
                for rel_k in manifest_keys:
                    if rel_k in delta_files_set:
                        continue
                    src_f = (base_app_dir / rel_k).resolve()
                    src_f.relative_to(base_app_dir)
                    if not src_f.is_file():
                        raise AppUpdateError(f"Missing unchanged base file '{rel_k}' in {base_app_dir}")
                    dst_f = (staged_target / rel_k).resolve()
                    dst_f.relative_to(staged_target.resolve())
                    if link_or_copy_file(src_f, dst_f):
                        hardlinked_count += 1
                    else:
                        copied_count += 1
                logger.info(
                    "Staged unchanged base files from v%s (hardlinked=%d, copied=%d)",
                    delta_base_version,
                    hardlinked_count,
                    copied_count,
                )
            except Exception as exc:
                shutil.rmtree(staged_target, ignore_errors=True)
                if isinstance(exc, AppUpdateError):
                    raise
                if is_disk_full_error(exc):
                    raise AppUpdateError(
                        t("update_dialog.err_disk_full", path=str(self.install_root))
                    ) from exc
                raise AppUpdateError(f"Failed linking unchanged base files for delta update: {exc}") from exc

        logger.info("Extracting package to staging area: %s", staged_target)
        extractor = SafeArchiveExtractor()
        try:
            extractor.extract_all(pkg, staged_target)
            if is_delta_pkg:
                (staged_target / "delta_meta.json").unlink(missing_ok=True)
        except OSError as exc:
            shutil.rmtree(staged_target, ignore_errors=True)
            if is_disk_full_error(exc):
                raise AppUpdateError(
                    t("update_dialog.err_disk_full", path=str(self.install_root))
                ) from exc
            raise AppUpdateError(f"Error during package extraction: {exc}") from exc
        except UpdateSecurityError as exc:
            shutil.rmtree(staged_target, ignore_errors=True)
            raise AppUpdateError(f"Security violation during package extraction: {exc}") from exc

        # Step 3: Verify manifest integrity STRICTLY ONCE in .staging/<target_version> (Rule 3)
        is_intact, reason = verify_manifest_integrity(manifest_data, staged_target)
        if not is_intact:
            shutil.rmtree(staged_target, ignore_errors=True)
            raise AppUpdateError(f"Manifest integrity verification failed: {reason}")

        manifest_sha256 = compute_file_sha256(staged_target / "manifest.json")

        # Step 4..8: Promote, health-check, backup, and activate atomically (skip redundant second hash pass)
        return self.activate_staged_update(
            target_version=target_version,
            verify=False,
            _preverified_manifest_data=manifest_data,
            _preverified_manifest_sha256=manifest_sha256,
        )

    def activate_staged_update(
        self,
        target_version: str,
        verify: bool = True,
        _preverified_manifest_data: Optional[Dict[str, Any]] = None,
        _preverified_manifest_sha256: Optional[str] = None,
    ) -> Dict[str, Any]:
        """Promote .staging/<target_version> -> apps/<target_version>, health-check, and activate."""
        staged_target = self.staging_dir / target_version
        manifest_path_staged = staged_target / "manifest.json"

        manifest_data = _preverified_manifest_data
        if manifest_data is None:
            if not manifest_path_staged.is_file():
                raise AppUpdateError(f"Staged manifest missing: {manifest_path_staged}")
            manifest_data = json.loads(manifest_path_staged.read_text(encoding="utf-8"))

        entrypoint = str(manifest_data.get("entrypoint") or "SSBOM_App.py")
        if not is_safe_relative_path(entrypoint):
            raise AppUpdateError(f"Unsafe entrypoint specified in manifest: '{entrypoint}'")

        if verify:
            is_intact, reason = verify_manifest_integrity(manifest_data, staged_target)
            if not is_intact:
                shutil.rmtree(staged_target, ignore_errors=True)
                raise AppUpdateError(f"Manifest integrity verification failed: {reason}")

        manifest_sha256 = _preverified_manifest_sha256 or compute_file_sha256(manifest_path_staged)

        self.apps_dir.mkdir(parents=True, exist_ok=True)
        final_app_dir = self.apps_dir / target_version
        if final_app_dir.exists():
            shutil.rmtree(final_app_dir, ignore_errors=True)

        try:
            os.replace(str(staged_target), str(final_app_dir))
        except OSError:
            try:
                shutil.move(str(staged_target), str(final_app_dir))
            except Exception as exc:
                shutil.rmtree(staged_target, ignore_errors=True)
                if is_disk_full_error(exc):
                    raise AppUpdateError(
                        t("update_dialog.err_disk_full", path=str(self.install_root))
                    ) from exc
                raise AppUpdateError(f"Failed to promote staged files to apps directory: {exc}") from exc

        health_passed = self._run_health_check(final_app_dir, entrypoint)
        if not health_passed:
            shutil.rmtree(final_app_dir, ignore_errors=True)
            raise AppUpdateError(
                f"Health check failed for version {target_version}. Aborting update."
            )

        self._backup_runtime_data(target_version)

        self._activate_version_atomically(
            target_version=target_version,
            entrypoint=f"apps/{target_version}/{entrypoint}",
            manifest_sha256=manifest_sha256,
        )

        # Clean only lightweight staging leftovers synchronously; prune old versions asynchronously after restart
        self.clean_staging_cache()

        logger.info("Update to version %s successfully installed and activated!", target_version)
        return {
            "version": target_version,
            "manifest_sha256": manifest_sha256,
            "installed_at": datetime.now(timezone.utc).isoformat() + "Z",
            "entrypoint": f"apps/{target_version}/{entrypoint}",
        }

    def prune_old_versions(
        self,
        keep_versions: Optional[Set[str]] = None,
        keep_backups: int = 3,
        keep_downloads: int = 2,
    ) -> Dict[str, int]:
        """Remove obsolete apps/, old update downloads, and excess backups safely.

        Never removes active_version, previous_version, running build version, or any
        cached package currently referenced by .updates/pending_update.json.
        """
        protected: Set[str] = set(keep_versions or set())
        protected.add(self.get_active_version())

        build_ver = get_build_version()
        if build_ver and build_ver != "unknown":
            protected.add(build_ver)

        if self.previous_json_path.is_file():
            try:
                prev_data = json.loads(self.previous_json_path.read_text(encoding="utf-8"))
                prev_ver = str(prev_data.get("active_version") or "").strip()
                if prev_ver:
                    protected.add(prev_ver)
            except Exception as exc:
                logger.warning("Failed to read previous.json (%s): %s", self.previous_json_path, exc)

        pending_pkg_names: Set[str] = set()
        pending_file = self.install_root / ".updates" / "pending_update.json"
        if pending_file.is_file():
            try:
                pend = json.loads(pending_file.read_text(encoding="utf-8"))
                p_ver = str(pend.get("version") or "").strip()
                if p_ver:
                    protected.add(p_ver)
                p_name = str(pend.get("package_name") or "").strip()
                if p_name:
                    pending_pkg_names.add(p_name)
                fb_name = str(pend.get("fallback_package_name") or "").strip()
                if fb_name:
                    pending_pkg_names.add(fb_name)
            except Exception as exc:
                logger.warning("Failed to read pending_update.json (%s): %s", pending_file, exc)

        removed_apps = 0
        if self.apps_dir.is_dir():
            for sub in list(self.apps_dir.iterdir()):
                if not sub.is_dir() or sub.name in protected:
                    continue
                try:
                    shutil.rmtree(sub)
                    removed_apps += 1
                except OSError as exc:
                    logger.debug("Skipping prune for active/locked app dir %s: %s", sub, exc)

        removed_downloads = 0
        if self.downloads_dir.is_dir():
            dl_files = [
                f for f in self.downloads_dir.iterdir()
                if f.is_file() and f.name not in pending_pkg_names
            ]
            dl_files.sort(key=lambda p: p.stat().st_mtime, reverse=True)
            for obsolete in dl_files[max(0, keep_downloads):]:
                try:
                    obsolete.unlink()
                    removed_downloads += 1
                except OSError:
                    pass

        removed_backups = 0
        if self.backups_dir.is_dir():
            bak_dirs = [d for d in self.backups_dir.iterdir() if d.is_dir()]
            bak_dirs.sort(key=lambda p: p.stat().st_mtime, reverse=True)
            for old_bak in bak_dirs[max(0, keep_backups):]:
                try:
                    shutil.rmtree(old_bak)
                    removed_backups += 1
                except OSError:
                    pass

        return {
            "removed_apps": removed_apps,
            "removed_downloads": removed_downloads,
            "removed_backups": removed_backups,
        }

    def prune_old_versions_async(
        self,
        keep_versions: Optional[Set[str]] = None,
        keep_backups: int = 3,
        keep_downloads: int = 2,
    ) -> threading.Thread:
        """Deferred Rule-4 cleanup executed in a background daemon thread after startup."""
        def _run() -> None:
            try:
                summary = self.prune_old_versions(
                    keep_versions=keep_versions,
                    keep_backups=keep_backups,
                    keep_downloads=keep_downloads,
                )
                if any(summary.values()):
                    logger.info("Background update pruning complete: %s", summary)
            except Exception as exc:
                logger.debug("Background update pruning skipped: %s", exc)

        thread = threading.Thread(target=_run, daemon=True)
        thread.start()
        return thread

    def _run_health_check(self, app_dir: Path, entrypoint: str) -> bool:
        """Run health check against the newly deployed app directory in an isolated profile."""
        entry_file = app_dir / entrypoint
        if not entry_file.is_file():
            logger.error("Health check target entrypoint not found: %s", entry_file)
            return False

        with tempfile.TemporaryDirectory() as temp_localappdata:
            env = os.environ.copy()
            env["LOCALAPPDATA"] = temp_localappdata
            env["PYTHONPATH"] = str(app_dir)

            if entry_file.suffix.lower() == ".exe":
                cmd = [str(entry_file), "--health-check"]
            else:
                cmd = [sys.executable, str(entry_file), "--health-check"]
            logger.info("Running health check command: %s", " ".join(cmd))

            try:
                res = subprocess.run(
                    cmd,
                    cwd=str(app_dir),
                    env=env,
                    stdout=subprocess.PIPE,
                    stderr=subprocess.PIPE,
                    text=True,
                    timeout=60,
                )
                if res.returncode == 0:
                    logger.info("Health check passed successfully: %s", res.stdout.strip())
                    return True
                logger.error(
                    "Health check returned non-zero exit code %d. Stderr: %s",
                    res.returncode,
                    res.stderr,
                )
                return False
            except subprocess.TimeoutExpired:
                logger.error("Health check timed out after 60 seconds.")
                return False
            except Exception as exc:
                logger.error("Error executing health check process: %s", exc)
                return False

    def _backup_runtime_data(self, target_version: str) -> None:
        """Backup database and runtime files to backups/before-<target_version>/."""
        backup_folder = self.backups_dir / f"before-{target_version}"
        backup_folder.mkdir(parents=True, exist_ok=True)

        inventory: Dict[str, Any] = {
            "created_at": datetime.now(timezone.utc).isoformat() + "Z",
            "target_version": target_version,
            "files": {},
        }

        for db_file in self.install_root.glob("*.db"):
            dest = backup_folder / db_file.name
            shutil.copy2(db_file, dest)
            inventory["files"][db_file.name] = {
                "sha256": compute_file_sha256(dest),
                "size": dest.stat().st_size,
            }

        for db_file in self.install_root.glob("*.sqlite*"):
            dest = backup_folder / db_file.name
            shutil.copy2(db_file, dest)
            inventory["files"][db_file.name] = {
                "sha256": compute_file_sha256(dest),
                "size": dest.stat().st_size,
            }

        with open(backup_folder / "backup.json", "w", encoding="utf-8") as fp:
            json.dump(inventory, fp, indent=2)

    def _activate_version_atomically(
        self,
        target_version: str,
        entrypoint: str,
        manifest_sha256: str,
    ) -> None:
        """Atomically promote target_version as the new current.json pointer."""
        if self.current_json_path.is_file():
            tmp_prev = self.previous_json_path.with_suffix(".tmp")
            shutil.copy2(self.current_json_path, tmp_prev)
            tmp_prev.replace(self.previous_json_path)

        new_state = {
            "active_version": target_version,
            "entrypoint": entrypoint,
            "manifest_sha256": manifest_sha256,
            "updated_at": datetime.now(timezone.utc).isoformat() + "Z",
        }

        tmp_current = self.current_json_path.with_suffix(".tmp")
        with open(tmp_current, "w", encoding="utf-8") as fp:
            json.dump(new_state, fp, indent=2)

        tmp_current.replace(self.current_json_path)
        logger.info("Successfully activated version %s in current.json", target_version)

    def rollback_activation(self) -> bool:
        """Roll back active version to previous.json if available and valid."""
        if not self.previous_json_path.is_file():
            logger.warning("No previous.json found. Rollback is not possible.")
            return False

        try:
            with open(self.previous_json_path, "r", encoding="utf-8") as fp:
                prev_data = json.load(fp)
        except Exception as exc:
            logger.error("Failed to read previous.json during rollback: %s", exc)
            return False

        prev_version = prev_data.get("active_version")
        prev_entry = prev_data.get("entrypoint")
        if not prev_version or not prev_entry:
            logger.error("Invalid previous.json format: missing version or entrypoint.")
            return False

        entry_path = self.install_root / prev_entry
        if not entry_path.is_file():
            logger.error("Rollback target entrypoint does not exist on disk: %s", entry_path)
            return False

        old_current_data = self.get_current_state()

        tmp_curr = self.current_json_path.with_suffix(".tmp")
        with open(tmp_curr, "w", encoding="utf-8") as fp:
            json.dump(prev_data, fp, indent=2)
        tmp_curr.replace(self.current_json_path)

        tmp_prev = self.previous_json_path.with_suffix(".tmp")
        with open(tmp_prev, "w", encoding="utf-8") as fp:
            json.dump(old_current_data, fp, indent=2)
        tmp_prev.replace(self.previous_json_path)

        logger.info("Successfully rolled back active version to: %s", prev_version)
        return True


def get_build_version() -> str:
    """Version of the code that is actually running (not the install pointer)."""
    if getattr(sys, "frozen", False):
        candidates = [Path(sys.executable).resolve().parent / "release.json"]
        meipass = getattr(sys, "_MEIPASS", None)
        if meipass:
            candidates.append(Path(meipass) / "release.json")
    else:
        candidates = [Path(__file__).resolve().parents[2] / "release.json"]

    for cand in candidates:
        try:
            if cand.is_file():
                with open(cand, "r", encoding="utf-8") as fp:
                    version = json.load(fp).get("version")
                if version:
                    return str(version)
        except Exception as exc:
            logger.warning("Cannot read build version from %s: %s", cand, exc)
    return "unknown"


def get_build_release_notes() -> str:
    """Release notes bundled with the running build (release.json 'notes'), if any."""
    base = Path(sys.executable).resolve().parent if getattr(sys, "frozen", False) else Path(__file__).resolve().parents[2]
    try:
        with open(base / "release.json", "r", encoding="utf-8") as fp:
            return str(json.load(fp).get("notes") or "")
    except Exception:
        return ""
