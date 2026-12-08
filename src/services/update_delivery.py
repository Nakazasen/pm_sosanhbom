"""Update Delivery Service for SSBOM Manager.

Handles discovering, checking, and safely caching full (.mpupdate) and differential (.mpdelta)
update packages from LAN or HTTP sources.
Strictly adheres to policy HASH_ONLY_LAN & Rule 6 (>= 3.5s LAN SMB discovery timeout).
"""

from __future__ import annotations

import json
import logging
import os
import re
import threading
import urllib.error
import urllib.request
from dataclasses import dataclass
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Callable, Dict, List, Optional, Tuple

from src.core.path_utils import safe_exists, safe_is_file
from src.services.update_security import (
    CHUNK_SIZE_BYTES,
    UpdateSecurityError,
    compute_file_sha256,
    is_safe_relative_path,
)

logger = logging.getLogger("update_delivery")

DEFAULT_SMB_DISCOVERY_TIMEOUT = 4.5  # Rule 6: >= 3.5s for cold Windows UNC/SMB metadata probes


class UpdateDeliveryError(Exception):
    """Raised when discovering or downloading updates fails."""
    pass


@dataclass
class UpdateCandidate:
    """Represents a validated update candidate discovered from a catalog."""
    version: str
    package_name: str
    package_sha256: str
    package_size: int
    release_notes: str
    source_location: str
    local_cached_package: Optional[Path] = None
    channel: str = "stable"
    min_app_version: Optional[str] = None
    min_launcher_version: Optional[str] = None
    database_schema: Optional[int] = None
    is_delta: bool = False
    base_version: Optional[str] = None
    changed_files: int = 0
    fallback_package_name: Optional[str] = None
    fallback_package_sha256: Optional[str] = None
    fallback_package_size: Optional[int] = None


def parse_version_tuple(v_str: str) -> Tuple[int, ...]:
    """Parse a semantic or dotted version string into a tuple of integers."""
    if not v_str or not isinstance(v_str, str):
        return (0,)
    clean = re.sub(r"[^\d.]", "", v_str.strip())
    if not clean:
        return (0,)
    parts = clean.split(".")
    try:
        return tuple(int(p) for p in parts if p)
    except ValueError:
        return (0,)


def is_version_greater(candidate_ver: str, current_ver: str) -> bool:
    """Return True if candidate_ver is strictly greater than current_ver."""
    return parse_version_tuple(candidate_ver) > parse_version_tuple(current_ver)


class UpdateDeliveryService:
    """Manages update sources configuration, latest.json catalog inspection,

    and safe atomic downloading of .mpdelta/.mpupdate packages into the local update cache.
    """

    def __init__(
        self,
        base_dir: Path,
        current_version: str = "1.0.0",
        programdata_dir: Optional[Path] = None,
        source_timeout_sec: float = DEFAULT_SMB_DISCOVERY_TIMEOUT,
    ) -> None:
        self.base_dir = Path(base_dir).resolve()
        self.current_version = current_version
        self.programdata_dir = (
            Path(programdata_dir).resolve()
            if programdata_dir
            else Path(os.environ.get("PROGRAMDATA", "C:/ProgramData")) / "SSBOM_Manager"
        )
        self.source_timeout_sec = max(3.5, float(source_timeout_sec))
        self.cache_dir = self.base_dir / ".updates" / "downloads"
        self.cache_dir.mkdir(parents=True, exist_ok=True)

    @property
    def install_root(self) -> Path:
        return self.base_dir

    @property
    def pending_update_path(self) -> Path:
        return self.base_dir / ".updates" / "pending_update.json"

    def load_sources_configuration(self) -> Dict[str, Any]:
        """Load sources config in ascending priority:

        1. Default bundled: update_sources.default.json (base_dir, apps/<ver>/, exe dir, _MEIPASS)
        2. Runtime override: <base_dir>/update_sources.json
        3. Company policy: %PROGRAMDATA%/SSBOM_Manager/update_sources.json
        4. Fallback: <base_dir>/config/settings.json (paths.update_dir)
        """
        import sys

        config: Dict[str, Any] = {
            "schema": 1,
            "startup_check": True,
            "sources": [],
        }

        candidates = [
            self.base_dir / "update_sources.default.json",
            self.base_dir / "apps" / self.current_version / "update_sources.default.json",
        ]
        if getattr(sys, "frozen", False):
            exe_dir = Path(sys.executable).resolve().parent
            candidates.append(exe_dir / "update_sources.default.json")
            meipass = getattr(sys, "_MEIPASS", None)
            if meipass:
                candidates.append(Path(meipass) / "update_sources.default.json")

        for default_file in candidates:
            if safe_is_file(default_file):
                try:
                    with open(default_file, "r", encoding="utf-8") as fp:
                        data = json.load(fp)
                        if isinstance(data, dict):
                            config.update(data)
                            break
                except Exception as exc:
                    logger.warning("Could not read bundled sources config from %s: %s", default_file, exc)

        override_file = self.base_dir / "update_sources.json"
        if safe_is_file(override_file):
            try:
                with open(override_file, "r", encoding="utf-8") as fp:
                    data = json.load(fp)
                    if isinstance(data, dict):
                        config.update(data)
            except Exception as exc:
                logger.warning("Could not read local override sources config: %s", exc)

        policy_file = self.programdata_dir / "update_sources.json"
        if safe_is_file(policy_file):
            try:
                with open(policy_file, "r", encoding="utf-8") as fp:
                    data = json.load(fp)
                    if isinstance(data, dict):
                        config.update(data)
            except Exception as exc:
                logger.warning("Could not read company policy sources config: %s", exc)

        if not config.get("sources"):
            settings_paths = [self.base_dir / "config" / "settings.json"]
            for cfg_file in settings_paths:
                if safe_is_file(cfg_file):
                    try:
                        with open(cfg_file, "r", encoding="utf-8") as fp:
                            settings_data = json.load(fp)
                        update_dir = settings_data.get("paths", {}).get("update_dir", "").strip()
                        if update_dir:
                            config["sources"] = [{
                                "type": "folder",
                                "location": update_dir,
                                "enabled": True,
                            }]
                        break
                    except Exception as exc:
                        logger.debug("Could not read update_dir from settings.json: %s", exc)

        return config

    def check_for_updates(self) -> Optional[UpdateCandidate]:
        """Query enabled sources for the highest valid update candidate greater than current version."""
        config = self.load_sources_configuration()
        sources = config.get("sources", [])
        best_candidate: Optional[UpdateCandidate] = None

        for src in sources:
            if not isinstance(src, dict) or not src.get("enabled", True):
                continue

            src_type = src.get("type", "folder")
            location = src.get("location", "")
            if not location:
                continue

            try:
                candidate = self._inspect_source(src_type, location)
                if candidate and is_version_greater(candidate.version, self.current_version):
                    if (
                        best_candidate is None
                        or is_version_greater(candidate.version, best_candidate.version)
                    ):
                        best_candidate = candidate
            except Exception as exc:
                logger.warning("Failed inspecting update source '%s': %s", location, exc)

        if best_candidate:
            logger.info(
                "Phát hiện bản cập nhật mới v%s (bản hiện tại: v%s, %s)",
                best_candidate.version,
                self.current_version,
                f"delta {best_candidate.changed_files} files" if best_candidate.is_delta else "full",
            )
        return best_candidate

    def _inspect_folder_sync(self, location: str) -> Optional[UpdateCandidate]:
        """Synchronously inspect a local or UNC folder source for latest.json."""
        folder_path = Path(location)
        if not safe_exists(folder_path):
            loc_norm = location.replace("/", "\\")
            if loc_norm.lower().startswith(r"\\fstvn01\data"):
                alt_loc = r"\\fstvn01.kdtvn.local" + loc_norm[len(r"\\fstvn01") :]
                alt_path = Path(alt_loc)
                if safe_exists(alt_path):
                    folder_path = alt_path
                    location = alt_loc
            if not safe_exists(folder_path):
                logger.debug("LAN source folder does not exist: %s", folder_path)
                return None

        latest_file = folder_path / "latest.json"
        if not safe_is_file(latest_file):
            logger.debug("No latest.json found in: %s", folder_path)
            return None

        try:
            with open(latest_file, "r", encoding="utf-8") as fp:
                catalog_data = json.load(fp)
        except Exception as exc:
            logger.warning("Could not parse %s: %s", latest_file, exc)
            return None

        return self._parse_catalog_data(catalog_data, source_location=location)

    def _inspect_source(self, src_type: str, location: str) -> Optional[UpdateCandidate]:
        """Inspect a single source with bounded >= 3.5s discovery timeout."""
        if src_type == "folder":
            result_box: List[Optional[UpdateCandidate]] = [None]
            err_box: List[Optional[Exception]] = [None]

            def _probe() -> None:
                try:
                    result_box[0] = self._inspect_folder_sync(location)
                except Exception as exc:
                    err_box[0] = exc

            worker = threading.Thread(target=_probe, daemon=True)
            worker.start()
            worker.join(timeout=self.source_timeout_sec)
            if worker.is_alive():
                logger.warning(
                    "Timed out inspecting LAN update source '%s' after %.1fs",
                    location,
                    self.source_timeout_sec,
                )
                return None
            if err_box[0] is not None:
                raise err_box[0]
            return result_box[0]

        elif src_type in ("http", "https"):
            url = location.rstrip("/") + "/latest.json"
            req = urllib.request.Request(url, headers={"User-Agent": "SSBOM_UpdateClient/1.0"})
            with urllib.request.urlopen(req, timeout=max(10.0, self.source_timeout_sec)) as response:
                if response.status == 200:
                    raw_data = response.read().decode("utf-8")
                    catalog_data = json.loads(raw_data)
                    return self._parse_catalog_data(catalog_data, source_location=location)
            return None

        else:
            logger.warning("Unsupported source type: %s", src_type)
            return None

    def _parse_catalog_data(
        self, catalog_data: Dict[str, Any], source_location: str
    ) -> Optional[UpdateCandidate]:
        """Validate catalog data schema and select .mpdelta when applicable, with .mpupdate fallback."""
        if not isinstance(catalog_data, dict):
            raise UpdateDeliveryError("Invalid catalog format: root must be a JSON object.")

        version = catalog_data.get("version")
        if not version or not isinstance(version, str):
            raise UpdateDeliveryError("Catalog missing valid 'version' string.")

        pkg_name = catalog_data.get("package") or catalog_data.get("package_name")
        if not pkg_name or not isinstance(pkg_name, str) or not is_safe_relative_path(pkg_name):
            raise UpdateDeliveryError(f"Catalog has invalid package filename: '{pkg_name}'")

        pkg_sha256 = (catalog_data.get("sha256") or catalog_data.get("package_sha256") or "").lower()
        if len(pkg_sha256) != 64 or not re.match(r"^[0-9a-f]{64}$", pkg_sha256):
            raise UpdateDeliveryError(f"Catalog has invalid 64-hex SHA-256: '{pkg_sha256}'")

        pkg_size = catalog_data.get("size") or catalog_data.get("package_size") or 0
        if not isinstance(pkg_size, int) or pkg_size <= 0:
            raise UpdateDeliveryError(f"Catalog has invalid package size: {pkg_size}")

        raw_notes = str(catalog_data.get("notes") or catalog_data.get("release_notes") or "")
        release_notes = raw_notes[:2000]
        channel = str(catalog_data.get("channel") or "stable")
        min_app_ver = catalog_data.get("min_app_version")
        min_launcher_ver = catalog_data.get("min_launcher_version")
        db_schema = catalog_data.get("database_schema")

        # Prefer differential .mpdelta when base_version manifest is installed locally
        deltas = catalog_data.get("deltas")
        base_manifest = self.base_dir / "apps" / self.current_version / "manifest.json"
        if isinstance(deltas, dict) and self.current_version in deltas and safe_is_file(base_manifest):
            delta_entry = deltas.get(self.current_version)
            if isinstance(delta_entry, dict):
                d_pkg = delta_entry.get("package") or delta_entry.get("package_name")
                d_sha = str(delta_entry.get("sha256") or delta_entry.get("package_sha256") or "").lower()
                d_size = delta_entry.get("size") or delta_entry.get("package_size") or 0
                d_changed = int(delta_entry.get("changed_files") or 0)
                is_http = source_location.startswith(("http://", "https://"))
                delta_exists_at_source = is_http or safe_is_file(Path(source_location) / str(d_pkg or ""))
                if (
                    isinstance(d_pkg, str)
                    and is_safe_relative_path(d_pkg)
                    and len(d_sha) == 64
                    and bool(re.match(r"^[0-9a-f]{64}$", d_sha))
                    and isinstance(d_size, int)
                    and d_size > 0
                    and delta_exists_at_source
                ):
                    logger.info(
                        "Chọn gói cập nhật vi phân (Delta) %s (%d bytes, %d tệp) từ v%s -> v%s",
                        d_pkg,
                        d_size,
                        d_changed,
                        self.current_version,
                        version,
                    )
                    return UpdateCandidate(
                        version=version,
                        package_name=d_pkg,
                        package_sha256=d_sha,
                        package_size=d_size,
                        release_notes=release_notes,
                        source_location=source_location,
                        channel=channel,
                        min_app_version=str(min_app_ver) if min_app_ver else None,
                        min_launcher_version=str(min_launcher_ver) if min_launcher_ver else None,
                        database_schema=int(db_schema) if db_schema is not None else None,
                        is_delta=True,
                        base_version=self.current_version,
                        changed_files=d_changed,
                        fallback_package_name=pkg_name,
                        fallback_package_sha256=pkg_sha256,
                        fallback_package_size=pkg_size,
                    )

        return UpdateCandidate(
            version=version,
            package_name=pkg_name,
            package_sha256=pkg_sha256,
            package_size=pkg_size,
            release_notes=release_notes,
            source_location=source_location,
            channel=channel,
            min_app_version=str(min_app_ver) if min_app_ver else None,
            min_launcher_version=str(min_launcher_ver) if min_launcher_ver else None,
            database_schema=int(db_schema) if db_schema is not None else None,
        )

    def download_package(
        self,
        candidate: UpdateCandidate,
        progress_callback: Optional[Callable[[int, int], None]] = None,
    ) -> Path:
        """Download or copy package atomically into .updates/downloads/<pkg>."""
        final_path = self.cache_dir / candidate.package_name

        if final_path.is_file():
            if (
                final_path.stat().st_size == candidate.package_size
                and compute_file_sha256(final_path) == candidate.package_sha256
            ):
                logger.info("Found valid existing cached package: %s", final_path)
                candidate.local_cached_package = final_path
                return final_path
            try:
                final_path.unlink()
            except OSError:
                pass

        part_path = self.cache_dir / f"{candidate.package_name}.part"
        if part_path.exists():
            try:
                part_path.unlink()
            except OSError:
                pass

        logger.info(
            "Downloading/copying update package %s from %s...",
            candidate.package_name,
            candidate.source_location,
        )

        source_loc = candidate.source_location
        if source_loc.startswith("http://") or source_loc.startswith("https://"):
            pkg_url = source_loc.rstrip("/") + "/" + candidate.package_name
            req = urllib.request.Request(pkg_url, headers={"User-Agent": "SSBOM_UpdateClient/1.0"})
            with urllib.request.urlopen(req, timeout=30) as resp, open(part_path, "wb") as out_fp:
                downloaded = 0
                while chunk := resp.read(CHUNK_SIZE_BYTES):
                    out_fp.write(chunk)
                    downloaded += len(chunk)
                    if progress_callback:
                        progress_callback(downloaded, candidate.package_size)
        else:
            source_folder = Path(source_loc)
            source_file = source_folder / candidate.package_name
            if not safe_is_file(source_file):
                raise FileNotFoundError(f"Package file not found at source: {source_file}")

            with open(source_file, "rb") as in_fp, open(part_path, "wb") as out_fp:
                copied = 0
                while chunk := in_fp.read(CHUNK_SIZE_BYTES):
                    out_fp.write(chunk)
                    copied += len(chunk)
                    if progress_callback:
                        progress_callback(copied, candidate.package_size)

        actual_size = part_path.stat().st_size
        if actual_size != candidate.package_size:
            part_path.unlink(missing_ok=True)
            raise UpdateDeliveryError(
                f"Downloaded package size mismatch: expected {candidate.package_size} bytes, "
                f"got {actual_size} bytes."
            )

        actual_sha256 = compute_file_sha256(part_path)
        if actual_sha256 != candidate.package_sha256:
            part_path.unlink(missing_ok=True)
            raise UpdateDeliveryError(
                f"Downloaded package SHA-256 mismatch: expected {candidate.package_sha256}, "
                f"got {actual_sha256}."
            )

        part_path.replace(final_path)
        logger.info("Successfully verified and cached update package to: %s", final_path)
        candidate.local_cached_package = final_path
        return final_path

    def download_fallback_package(
        self,
        candidate: UpdateCandidate,
        progress_callback: Optional[Callable[[int, int], None]] = None,
    ) -> Path:
        """Download full .mpupdate fallback package when a .mpdelta package cannot be applied."""
        if (
            not candidate.fallback_package_name
            or not candidate.fallback_package_sha256
            or not candidate.fallback_package_size
        ):
            raise UpdateDeliveryError("Candidate does not declare a full fallback package.")

        fallback_cand = UpdateCandidate(
            version=candidate.version,
            package_name=candidate.fallback_package_name,
            package_sha256=candidate.fallback_package_sha256,
            package_size=candidate.fallback_package_size,
            release_notes=candidate.release_notes,
            source_location=candidate.source_location,
            channel=candidate.channel,
            min_app_version=candidate.min_app_version,
            min_launcher_version=candidate.min_launcher_version,
            database_schema=candidate.database_schema,
            is_delta=False,
        )
        return self.download_package(fallback_cand, progress_callback=progress_callback)

    def write_pending_update_marker(self, candidate: UpdateCandidate, cached_path: Path) -> Path:
        """Record a verified cached update for seamless ~1-2s activation on next Launcher startup."""
        marker_path = self.pending_update_path
        marker_path.parent.mkdir(parents=True, exist_ok=True)
        payload: Dict[str, Any] = {
            "schema": 1,
            "version": candidate.version,
            "package_name": candidate.package_name,
            "package_path": str(Path(cached_path).resolve()),
            "package_sha256": candidate.package_sha256,
            "package_size": candidate.package_size,
            "is_delta": bool(candidate.is_delta),
            "base_version": candidate.base_version,
            "fallback_package_name": candidate.fallback_package_name,
            "fallback_package_sha256": candidate.fallback_package_sha256,
            "fallback_package_size": candidate.fallback_package_size,
            "source_location": candidate.source_location,
            "staged_at": datetime.now(timezone.utc).isoformat() + "Z",
        }
        tmp_path = marker_path.with_suffix(".tmp")
        tmp_path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
        tmp_path.replace(marker_path)
        logger.info("Staged pending_update.json for v%s (%s)", candidate.version, candidate.package_name)
        return marker_path

    def read_pending_update_marker(self) -> Optional[Dict[str, Any]]:
        """Read pending_update.json marker if present and valid."""
        marker = self.pending_update_path
        if not marker.is_file():
            return None
        try:
            data = json.loads(marker.read_text(encoding="utf-8"))
            return data if isinstance(data, dict) else None
        except Exception:
            return None

    def clear_pending_update_marker(self) -> None:
        """Remove pending_update.json marker if present."""
        try:
            self.pending_update_path.unlink(missing_ok=True)
        except Exception:
            pass
