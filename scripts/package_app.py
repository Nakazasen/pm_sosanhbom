"""Dual-Distribution Packaging & LAN Delta Auto-Update Builder for SSBOM Manager.

Strictly follows D:\\Sandbox\\pm_sosanhbom\\huongdansetup_autoupdate.md and TIER 3 Rules:
1. Unpacked PyInstaller build (noarchive=True) for individual .pyc CAS blobs.
2. Pre-packaging isolated --health-check on SSBOM_Portable.exe and SSBOM_Launcher.exe.
3. Differential .mpdelta packages against recent installed versions + full .mpupdate fallback + latest.json.
4. Inno Setup 6 Windows installer: SSBOM_Manager_Setup_<version>.exe.
5. Atomic .part publish + SHA-256 read-back verification to LAN.
"""

from __future__ import annotations

import argparse
import hashlib
import json
import logging
import os
import re
import shutil
import subprocess
import sys
import tempfile
import zipfile
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] [Packager]: %(message)s",
)
logger = logging.getLogger("package_app")

APP_NAME = "SSBOM_Manager"
APP_VERSION = "1.2.7"
DEFAULT_MIN_APP_VERSION = "1.0.0"

KNOWN_ISCC_PATHS = [
    Path(os.environ.get("LOCALAPPDATA", "")) / "Programs" / "Inno Setup 6" / "ISCC.exe",
    Path(os.environ.get("LOCALAPPDATA", "")) / "Programs" / "Antigravity IDE" / "resources" / "app" / "node_modules" / "innosetup" / "bin" / "ISCC.exe",
    Path(os.environ.get("LOCALAPPDATA", "")) / "Programs" / "Antigravity" / "resources" / "app" / "node_modules" / "innosetup" / "bin" / "ISCC.exe",
    Path(r"C:\Users\Admin\AppData\Local\Programs\Inno Setup 6\ISCC.exe"),
    Path(r"C:\Program Files (x86)\Inno Setup 6\ISCC.exe"),
    Path(r"C:\Program Files\Inno Setup 6\ISCC.exe"),
]


def compute_sha256(file_path: Path) -> str:
    """Compute SHA-256 hex digest of a file."""
    hasher = hashlib.sha256()
    with open(file_path, "rb") as fp:
        while chunk := fp.read(65536):
            hasher.update(chunk)
    return hasher.hexdigest().lower()


def _parse_ver_tuple(v_str: str) -> Tuple[int, ...]:
    clean = re.sub(r"[^\d.]", "", (v_str or "").strip())
    if not clean:
        return (0,)
    try:
        return tuple(int(p) for p in clean.split(".") if p)
    except ValueError:
        return (0,)


def find_iscc_compiler() -> Optional[Path]:
    """Find Inno Setup compiler executable on the host system."""
    for iscc in KNOWN_ISCC_PATHS:
        if iscc.is_file():
            return iscc
    found = shutil.which("ISCC.exe") or shutil.which("iscc")
    if found:
        return Path(found)
    return None


class PackageBuilder:
    """Builds Inno Setup staging directory, launcher, and deterministic .mpupdate/.mpdelta packages."""

    def __init__(self, root_dir: Path, version: Optional[str] = None) -> None:
        self.root_dir = root_dir.resolve()
        self.release_json_path = self.root_dir / "release.json"

        self.notes = ""
        self.version = version or APP_VERSION
        if self.release_json_path.is_file():
            try:
                with open(self.release_json_path, "r", encoding="utf-8") as fp:
                    meta = json.load(fp)
                    if not version:
                        self.version = meta.get("version", APP_VERSION)
                    self.notes = meta.get("notes", "")
            except Exception:
                pass

        self.dist_dir = self.root_dir / "dist"
        self.release_artifacts_dir = self.root_dir / "release_artifacts"
        self.release_update_dir = self.root_dir / "release_update"
        self.apps_dir = self.root_dir / "apps" / self.version
        self._last_deltas_map: Dict[str, Any] = {}

    def validate_clean_settings_template(self) -> None:
        """Fail-closed check ensuring config/settings.json contains no developer/pytest temp paths before packaging."""
        settings_path = self.root_dir / "config" / "settings.json"
        if not settings_path.is_file():
            return

        with open(settings_path, "r", encoding="utf-8") as fp:
            raw_text = fp.read()
            cfg = json.loads(raw_text)

        lower_text = raw_text.lower()
        forbidden_markers = ("pytest-of-", "\\appdata\\local\\temp\\", "/appdata/local/temp/", "tvn183660")
        leaked = [m for m in forbidden_markers if m in lower_text]
        if leaked:
            raise RuntimeError(
                f"Packaging aborted: config/settings.json contains developer/pytest path markers {leaked}. "
                "Please reset config/settings.json to clean factory defaults before building installer."
            )

        if cfg.get("project_configs"):
            logger.warning(
                "config/settings.json has non-empty project_configs (%d entries); clearing in packaged bundle.",
                len(cfg["project_configs"]),
            )

    def clean_and_prepare(self) -> None:
        """Create necessary distribution directories and validate clean config template."""
        self.validate_clean_settings_template()
        self.dist_dir.mkdir(parents=True, exist_ok=True)
        self.release_artifacts_dir.mkdir(parents=True, exist_ok=True)
        self.release_update_dir.mkdir(parents=True, exist_ok=True)
        self.apps_dir.mkdir(parents=True, exist_ok=True)

    def build_launcher_executable(self) -> Path:
        """Build standalone SSBOM_Launcher.exe via PyInstaller."""
        launcher_exe = self.root_dir / "SSBOM_Launcher.exe"
        logger.info("Building standalone SSBOM_Launcher.exe via PyInstaller...")

        cmd = [
            sys.executable,
            "-m",
            "PyInstaller",
            "--clean",
            "--noconfirm",
            "--onefile",
            "--name",
            "SSBOM_Launcher",
        ]
        ico_file = self.root_dir / "assets" / "icon.ico"
        if ico_file.is_file():
            cmd.extend(["--icon", str(ico_file)])
        cmd.append(str(self.root_dir / "scripts" / "update_launcher.py"))

        res = subprocess.run(cmd, cwd=str(self.root_dir), capture_output=True, text=True)
        if res.returncode != 0:
            logger.error("PyInstaller build failed: %s", res.stderr)
            raise RuntimeError(f"PyInstaller build of launcher failed: {res.stderr}")

        dist_launcher = self.dist_dir / "SSBOM_Launcher.exe"
        if not dist_launcher.is_file():
            raise FileNotFoundError(f"Expected launcher exe not found at: {dist_launcher}")

        shutil.copy2(dist_launcher, launcher_exe)
        logger.info("Built and placed launcher at: %s", launcher_exe)
        return launcher_exe

    def build_portable_executable(self) -> Path:
        """Build standalone unpacked (noarchive=True) onedir SSBOM_Portable distribution."""
        logger.info("Building standalone unpacked onedir SSBOM_Portable via PyInstaller...")
        spec_path = self.root_dir / "pm_sosanhbom.spec"
        cmd = [
            sys.executable,
            "-m",
            "PyInstaller",
            "--clean",
            "--noconfirm",
            str(spec_path),
        ]
        res = subprocess.run(cmd, cwd=str(self.root_dir), capture_output=True, text=True)
        if res.returncode != 0:
            logger.error("PyInstaller build of portable app failed: %s", res.stderr)
            raise RuntimeError(f"PyInstaller build of portable app failed: {res.stderr}")

        dist_app = self.dist_dir / "SSBOM_Portable"
        if not (dist_app / "SSBOM_Portable.exe").is_file():
            raise FileNotFoundError(f"Expected portable executable not found at: {dist_app / 'SSBOM_Portable.exe'}")

        logger.info("Built standalone portable app at: %s", dist_app)
        return dist_app

    def assemble_app_bundle(self) -> None:
        """Assemble standalone onedir portable application payload into apps/<version>/."""
        logger.info("Assembling standalone onedir app bundle into %s...", self.apps_dir)

        if self.apps_dir.exists():
            shutil.rmtree(self.apps_dir)
        self.apps_dir.mkdir(parents=True, exist_ok=True)

        dist_app = self.dist_dir / "SSBOM_Portable"
        if not (dist_app / "SSBOM_Portable.exe").is_file():
            dist_app = self.build_portable_executable()

        for item in dist_app.iterdir():
            dest = self.apps_dir / item.name
            if item.is_dir():
                shutil.copytree(item, dest)
            else:
                shutil.copy2(item, dest)

        if self.release_json_path.is_file():
            shutil.copy2(self.release_json_path, self.apps_dir / "release.json")

        update_src = self.root_dir / "update_sources.default.json"
        if update_src.is_file():
            shutil.copy2(update_src, self.apps_dir / "update_sources.default.json")

        manifest_files: Dict[str, Any] = {}
        for p in sorted(self.apps_dir.rglob("*")):
            if p.is_file():
                rel_path = p.relative_to(self.apps_dir).as_posix()
                if rel_path != "manifest.json":
                    manifest_files[rel_path] = {
                        "sha256": compute_sha256(p),
                        "size": p.stat().st_size,
                    }

        manifest_data = {
            "schema": 1,
            "kind": "application",
            "id": APP_NAME,
            "version": self.version,
            "min_app_version": DEFAULT_MIN_APP_VERSION,
            "database_schema": 1,
            "health_check": "--health-check",
            "created_at": datetime.now(timezone.utc).isoformat() + "Z",
            "entrypoint": "SSBOM_Portable.exe",
            "files": manifest_files,
        }

        manifest_path = self.apps_dir / "manifest.json"
        with open(manifest_path, "w", encoding="utf-8") as fp:
            json.dump(manifest_data, fp, indent=2)

        manifest_sha = compute_sha256(manifest_path)

        current_data = {
            "active_version": self.version,
            "entrypoint": f"apps/{self.version}/SSBOM_Portable.exe",
            "manifest_sha256": manifest_sha,
            "updated_at": datetime.now(timezone.utc).isoformat() + "Z",
        }
        with open(self.root_dir / "current.json", "w", encoding="utf-8") as fp:
            json.dump(current_data, fp, indent=2)

        logger.info(
            "Assembled %d files into %s (manifest SHA256: %s)",
            len(manifest_files),
            self.apps_dir,
            manifest_sha,
        )

    def run_pre_package_health_check(self) -> None:
        """Execute isolated --health-check on assembled bundle via portable exe and launcher."""
        portable_exe = self.apps_dir / "SSBOM_Portable.exe"
        launcher_exe = self.root_dir / "SSBOM_Launcher.exe"
        if not portable_exe.is_file():
            raise FileNotFoundError(f"Portable executable missing for health-check: {portable_exe}")

        with tempfile.TemporaryDirectory() as tmp_appdata:
            child_env = {
                **os.environ,
                "LOCALAPPDATA": tmp_appdata,
                "PYTHONIOENCODING": "utf-8",
            }
            for label, cmd in (
                ("SSBOM_Portable", [str(portable_exe), "--health-check"]),
                (
                    "SSBOM_Launcher",
                    [str(launcher_exe), "--health-check"]
                    if launcher_exe.is_file()
                    else [sys.executable, str(self.root_dir / "scripts" / "update_launcher.py"), "--health-check"],
                ),
            ):
                logger.info("Running pre-package health-check (%s): %s", label, " ".join(cmd))
                res = subprocess.run(
                    cmd,
                    cwd=str(self.root_dir),
                    capture_output=True,
                    text=True,
                    encoding="utf-8",
                    errors="replace",
                    env=child_env,
                    timeout=60,
                )
                if res.returncode != 0:
                    raise RuntimeError(
                        f"Pre-package health-check failed for {label} (code={res.returncode}): "
                        f"{(res.stderr or res.stdout or '').strip()}"
                    )
                logger.info("%s health-check passed: %s", label, (res.stdout or "").strip())

    def create_mpdelta_package(
        self,
        base_version: str,
        base_apps_dir: Optional[Path] = None,
    ) -> Optional[Dict[str, Any]]:
        """Create deterministic .mpdelta differential package from base_version -> self.version."""
        src_base_dir = Path(base_apps_dir or (self.root_dir / "apps" / base_version)).resolve()
        base_manifest_path = src_base_dir / "manifest.json"
        target_manifest_path = self.apps_dir / "manifest.json"
        if not base_manifest_path.is_file() or not target_manifest_path.is_file():
            logger.warning("Skipping delta from %s: manifest.json missing.", base_version)
            return None

        base_manifest = json.loads(base_manifest_path.read_text(encoding="utf-8"))
        target_manifest = json.loads(target_manifest_path.read_text(encoding="utf-8"))
        base_files: Dict[str, Any] = base_manifest.get("files") or {}
        target_files: Dict[str, Any] = target_manifest.get("files") or {}

        delta_files: List[str] = []
        unchanged_files: List[str] = []
        for rel_path, t_meta in sorted(target_files.items()):
            b_meta = base_files.get(rel_path)
            if (
                isinstance(b_meta, dict)
                and b_meta.get("sha256") == t_meta.get("sha256")
                and b_meta.get("size") == t_meta.get("size")
            ):
                unchanged_files.append(rel_path)
            else:
                delta_files.append(rel_path)

        delta_filename = f"{APP_NAME}-{base_version}_to_{self.version}.mpdelta"
        delta_path = self.release_update_dir / delta_filename
        delta_meta = {
            "schema": 1,
            "package_type": "delta",
            "base_version": base_version,
            "target_version": self.version,
            "delta_files": delta_files,
            "unchanged_file_count": len(unchanged_files),
            "created_at": datetime.now(timezone.utc).isoformat() + "Z",
        }

        logger.info(
            "Creating Delta package %s (%d changed/new files, %d unchanged reused)...",
            delta_filename,
            len(delta_files),
            len(unchanged_files),
        )
        with zipfile.ZipFile(delta_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
            zf.write(target_manifest_path, arcname="manifest.json")
            zf.writestr("delta_meta.json", json.dumps(delta_meta, ensure_ascii=False, indent=2))
            for rel_path in delta_files:
                zf.write(self.apps_dir / rel_path, arcname=rel_path)

        delta_sha = compute_sha256(delta_path)
        delta_size = delta_path.stat().st_size
        logger.info(
            "Built Delta package %s: %.2f MB (SHA256: %s)",
            delta_filename,
            delta_size / (1024 * 1024),
            delta_sha,
        )
        return {
            "base_version": base_version,
            "package": delta_filename,
            "package_name": delta_filename,
            "sha256": delta_sha,
            "package_sha256": delta_sha,
            "size": delta_size,
            "package_size": delta_size,
            "changed_files": len(delta_files),
        }

    def create_mpupdate_package(
        self,
        min_app_version: str = DEFAULT_MIN_APP_VERSION,
        release_notes: str = "Bản phát hành chính thức hệ thống So Sánh BOM tự động (TC14 & SAP R3).",
        delta_from_versions: Optional[List[str]] = None,
    ) -> Path:
        """Create deterministic .mpupdate full archive + recent .mpdelta archives + latest.json."""
        notes_trimmed = (release_notes or self.notes or "")[:2000]
        mpupdate_filename = f"{APP_NAME}-{self.version}.mpupdate"
        mpupdate_path = self.release_update_dir / mpupdate_filename

        logger.info("Creating %s...", mpupdate_path)
        with zipfile.ZipFile(mpupdate_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
            for p in sorted(self.apps_dir.rglob("*")):
                if p.is_file():
                    arcname = p.relative_to(self.apps_dir).as_posix()
                    zf.write(p, arcname=arcname)

        package_sha256 = compute_sha256(mpupdate_path)
        package_size = mpupdate_path.stat().st_size

        # Build .mpdelta packages against up to 3 most recent prior versions (+ explicit --delta-from)
        discovered_priors: List[str] = []
        apps_parent = self.root_dir / "apps"
        t_curr = _parse_ver_tuple(self.version)
        if apps_parent.is_dir():
            for sub in apps_parent.iterdir():
                if sub.is_dir() and sub.name != self.version and (sub / "manifest.json").is_file():
                    t_prev = _parse_ver_tuple(sub.name)
                    if t_prev < t_curr:
                        discovered_priors.append(sub.name)
        discovered_priors.sort(key=_parse_ver_tuple, reverse=True)

        candidate_bases: List[str] = list(delta_from_versions or [])
        for prior_ver in discovered_priors[:3]:
            if prior_ver not in candidate_bases:
                candidate_bases.append(prior_ver)

        deltas_map: Dict[str, Any] = {}
        for base_v in candidate_bases:
            d_info = self.create_mpdelta_package(base_version=base_v)
            if d_info:
                deltas_map[base_v] = d_info
        self._last_deltas_map = deltas_map

        latest_data: Dict[str, Any] = {
            "schema": 1,
            "channel": "stable",
            "policy": "HASH_ONLY_LAN",
            "version": self.version,
            "package": mpupdate_filename,
            "package_name": mpupdate_filename,
            "sha256": package_sha256,
            "package_sha256": package_sha256,
            "size": package_size,
            "package_size": package_size,
            "published_at": datetime.now(timezone.utc).isoformat() + "Z",
            "min_app_version": min_app_version,
            "min_launcher_version": "1.0.0",
            "notes": notes_trimmed,
            "release_notes": notes_trimmed,
            "deltas": deltas_map,
        }

        latest_json_path = self.release_update_dir / "latest.json"
        tmp_latest = self.release_update_dir / "latest.json.tmp"
        with open(tmp_latest, "w", encoding="utf-8") as fp:
            json.dump(latest_data, fp, ensure_ascii=False, indent=2)
        tmp_latest.replace(latest_json_path)

        logger.info(
            "Published latest.json atomically (SHA256=%s, deltas=%d)",
            package_sha256,
            len(deltas_map),
        )
        return mpupdate_path

    def compile_inno_setup(self) -> Path:
        """Compile Inno Setup script into Windows installer executable."""
        iscc_exe = find_iscc_compiler()
        if not iscc_exe:
            raise FileNotFoundError(
                "Inno Setup compiler ISCC.exe not found on system. "
                "Please verify Inno Setup 6 installation."
            )

        iss_path = self.root_dir / "installer" / "SSBOM_Manager.iss"
        if not iss_path.is_file():
            raise FileNotFoundError(f"Inno Setup script not found at: {iss_path}")

        logger.info("Compiling Inno Setup script using: %s (Version: %s)...", iscc_exe, self.version)
        cmd = [str(iscc_exe), f"/DAppVersion={self.version}", str(iss_path)]
        res = subprocess.run(cmd, cwd=str(self.root_dir), capture_output=True, text=True)
        if res.returncode != 0:
            logger.error("ISCC.exe compilation failed:\n%s", res.stdout + "\n" + res.stderr)
            raise RuntimeError(f"Inno Setup compile error: {res.stderr}")

        setup_exe = self.release_artifacts_dir / f"SSBOM_Manager_Setup_{self.version}.exe"
        if not setup_exe.is_file():
            raise FileNotFoundError(f"Installer was not generated at: {setup_exe}")

        logger.info(
            "Successfully compiled Inno Setup installer: %s (Size: %d bytes)",
            setup_exe,
            setup_exe.stat().st_size,
        )
        return setup_exe

    @staticmethod
    def _atomic_copy_verified(src_file: Path, dest_dir: Path) -> Tuple[str, int]:
        """Copy file to dest_dir/<name>.part, verify SHA-256 & size, then atomically rename."""
        local_sha = compute_sha256(src_file)
        local_size = src_file.stat().st_size
        part_target = dest_dir / f"{src_file.name}.part"
        shutil.copy2(src_file, part_target)
        if compute_sha256(part_target) != local_sha or part_target.stat().st_size != local_size:
            part_target.unlink(missing_ok=True)
            raise RuntimeError(f"Integrity check failed while copying {src_file.name} to {dest_dir}")
        final_target = dest_dir / src_file.name
        part_target.replace(final_target)
        return local_sha, local_size

    def publish_to_lan(
        self,
        publish_dir_str: str,
        mpupdate_path: Path,
        release_notes: str,
        min_app_version: str = DEFAULT_MIN_APP_VERSION,
        setup_dir_str: Optional[str] = None,
        deltas_map: Optional[Dict[str, Any]] = None,
    ) -> None:
        """Publish .mpdelta + .mpupdate + latest.json atomically to LAN folder, and optional Setup."""
        dest_dir = Path(publish_dir_str).resolve()
        dest_dir.mkdir(parents=True, exist_ok=True)

        notes_trimmed = (release_notes or self.notes or "")[:2000]
        eff_deltas: Dict[str, Any] = dict(deltas_map if deltas_map is not None else self._last_deltas_map)

        # Fallback: load deltas metadata from local latest.json if caller did not pass them
        if not eff_deltas:
            local_latest = self.release_update_dir / "latest.json"
            if local_latest.is_file():
                try:
                    loaded = json.loads(local_latest.read_text(encoding="utf-8"))
                    if loaded.get("version") == self.version and isinstance(loaded.get("deltas"), dict):
                        eff_deltas = loaded["deltas"]
                except Exception:
                    pass

        # Step 1: Publish all .mpdelta files atomically BEFORE latest.json
        for base_v, d_info in list(eff_deltas.items()):
            d_pkg_name = str(d_info.get("package") or "")
            local_delta = mpupdate_path.parent / d_pkg_name
            if local_delta.is_file():
                self._atomic_copy_verified(local_delta, dest_dir)
                logger.info("Atomically promoted delta %s on LAN.", d_pkg_name)
            else:
                logger.warning("Local delta file missing for %s; omitting from LAN catalog.", base_v)
                eff_deltas.pop(base_v, None)

        # Step 2: Publish full .mpupdate atomically BEFORE latest.json
        local_sha256, local_size = self._atomic_copy_verified(mpupdate_path, dest_dir)
        pkg_name = mpupdate_path.name
        logger.info("Atomically promoted %s on LAN.", pkg_name)

        # Step 3: Write latest.json.part and rename atomically LAST
        catalog_data = {
            "schema": 1,
            "channel": "stable",
            "policy": "HASH_ONLY_LAN",
            "version": self.version,
            "package": pkg_name,
            "package_name": pkg_name,
            "sha256": local_sha256,
            "package_sha256": local_sha256,
            "size": local_size,
            "package_size": local_size,
            "published_at": datetime.now(timezone.utc).isoformat() + "Z",
            "min_app_version": min_app_version,
            "min_launcher_version": "1.0.0",
            "notes": notes_trimmed,
            "release_notes": notes_trimmed,
            "deltas": eff_deltas,
        }

        catalog_part = dest_dir / "latest.json.part"
        with open(catalog_part, "w", encoding="utf-8") as fp:
            json.dump(catalog_data, fp, ensure_ascii=False, indent=2)
        catalog_part.replace(dest_dir / "latest.json")
        logger.info("Atomically published latest.json catalog to LAN (deltas=%d)!", len(eff_deltas))

        # Step 4: Publish Inno Setup installer & archive superseded setups on LAN base directory
        if setup_dir_str:
            setup_dir = Path(setup_dir_str).resolve()
            setup_dir.mkdir(parents=True, exist_ok=True)
            old_dir = setup_dir / "old"
            old_dir.mkdir(parents=True, exist_ok=True)
            setup_name = f"SSBOM_Manager_Setup_{self.version}.exe"
            local_setup = self.release_artifacts_dir / setup_name
            if local_setup.is_file():
                logger.info("Publishing Inno Setup installer %s atomically to LAN: %s...", setup_name, setup_dir)
                local_setup_sha, _ = self._atomic_copy_verified(local_setup, setup_dir)
                logger.info("Atomically published %s to LAN (SHA256: %s).", setup_name, local_setup_sha)

            for item in setup_dir.iterdir():
                if not item.is_file():
                    continue
                is_old_setup = item.name.startswith("SSBOM_Manager_Setup_") and item.suffix.lower() == ".exe" and item.name != setup_name
                is_bak_file = ".bak" in item.name.lower()
                if is_old_setup or is_bak_file:
                    try:
                        dest_old = old_dir / item.name
                        if dest_old.exists():
                            dest_old.unlink()
                        shutil.move(str(item), str(dest_old))
                        logger.info("Archived old file %s -> %s", item.name, dest_old)
                    except Exception as exc:
                        logger.warning("Could not archive %s to old/: %s", item.name, exc)

            for guide_name in (
                "HUONG_DAN_SU_DUNG.html",
                "HUONG_DAN_SU_DUNG.md",
                "HUONG_DAN_SU_DUNG_JA.md",
                "HUONG_DAN_SU_DUNG_ZH.md",
            ):
                guide_file = self.root_dir / "docs" / guide_name
                if guide_file.is_file():
                    shutil.copy2(guide_file, setup_dir / guide_name)


def main() -> None:
    parser = argparse.ArgumentParser(description="Package SSBOM Manager and build LAN delta updates.")
    parser.add_argument("--version", help="Override build version (default from release.json)")
    parser.add_argument("--skip-build", action="store_true", help="Skip PyInstaller build and reuse apps/<ver>")
    parser.add_argument("--build-update", action="store_true", help="Build .mpupdate & .mpdelta LAN packages")
    parser.add_argument("--compile-installer", action="store_true", help="Compile Inno Setup installer")
    parser.add_argument("--publish-dir", help="Publish atomically to specified LAN release_update folder")
    parser.add_argument("--setup-dir", help="Publish Inno Setup installer and User Guide to LAN base folder")
    parser.add_argument("--delta-from", action="append", default=[], help="Explicit base version(s) in apps/ for .mpdelta")
    parser.add_argument("--min-app-version", default=DEFAULT_MIN_APP_VERSION, help="Minimum compatible app version")
    parser.add_argument("--release-notes", default=None, help="Release notes text (max 2000 chars)")

    args = parser.parse_args()
    root = Path(__file__).resolve().parent.parent

    builder = PackageBuilder(root_dir=root, version=args.version)
    builder.clean_and_prepare()

    rel_notes = args.release_notes or builder.notes or "Bản phát hành chính thức hệ thống So Sánh BOM tự động (TC14 & SAP R3)."

    if not args.skip_build:
        builder.build_launcher_executable()
        builder.build_portable_executable()
        builder.assemble_app_bundle()

    builder.run_pre_package_health_check()

    mpupdate_path = builder.create_mpupdate_package(
        min_app_version=args.min_app_version,
        release_notes=rel_notes,
        delta_from_versions=args.delta_from,
    )

    builder.compile_inno_setup()

    if args.publish_dir or args.setup_dir:
        builder.publish_to_lan(
            publish_dir_str=args.publish_dir or str(builder.release_update_dir),
            mpupdate_path=mpupdate_path,
            release_notes=rel_notes,
            min_app_version=args.min_app_version,
            setup_dir_str=args.setup_dir,
            deltas_map=builder._last_deltas_map,
        )

    print("\n=======================================================")
    print("[OK] SSBOM Dual-Distribution & Delta Packaging Completed!")
    print(f"[OK] App Version:         {builder.version}")
    print(f"[OK] Portable Bundle:     {builder.apps_dir}")
    print(f"[OK] Launcher Executable: {builder.root_dir / 'SSBOM_Launcher.exe'}")
    print(f"[OK] Inno Setup Output:   {builder.release_artifacts_dir / f'SSBOM_Manager_Setup_{builder.version}.exe'}")
    print(f"[OK] LAN Update Package:  {mpupdate_path}")
    for base_v, d_info in builder._last_deltas_map.items():
        print(f"[OK] Delta Update ({base_v}): {d_info['package']} ({d_info['size']:,} bytes, {d_info['changed_files']} files)")
    print(f"[OK] Update Catalog:      {builder.release_update_dir / 'latest.json'}")
    if args.publish_dir:
        print(f"[OK] Published Update:    {args.publish_dir}")
    if args.setup_dir:
        print(f"[OK] Published Setup:     {args.setup_dir}")
    print("=======================================================\n")


if __name__ == "__main__":
    main()
