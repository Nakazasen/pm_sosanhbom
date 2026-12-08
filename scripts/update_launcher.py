"""Stable Update Launcher for SSBOM Manager.

Follows huongdansetup_autoupdate.md + TIER 3 Delta Auto-Update Rules:
- Supports --wait-for-pid <pid> for deterministic restart handoff before staging/launch.
- Applies cached .updates/pending_update.json (.mpdelta or .mpupdate) seamlessly on startup
  before launching the app (zero file locks), using NTFS hardlinks + single-pass verification.
- Reads current.json from install root and validates manifest_sha256 before launching.
- Supports --health-check flag for install bundle verification.
"""

from __future__ import annotations

import datetime
import hashlib
import json
import logging
import os
import re
import shutil
import subprocess
import sys
import time
import urllib.request
import zipfile
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] [Launcher]: %(message)s",
)
logger = logging.getLogger("SSBOM_Launcher")

MAX_EXTRACTED_BYTES = 1024 * 1024 * 1024  # 1 GB ceiling
MAX_EXTRACTED_FILES = 20_000
CHUNK_BYTES = 65536


def compute_sha256(file_path: Path) -> str:
    """Compute SHA-256 of a file in 64KB chunks."""
    hasher = hashlib.sha256()
    with open(file_path, "rb") as fp:
        while chunk := fp.read(CHUNK_BYTES):
            hasher.update(chunk)
    return hasher.hexdigest().lower()


def _parse_ver_tuple(v_str: str) -> Tuple[int, ...]:
    if not v_str or not isinstance(v_str, str):
        return (0,)
    clean = re.sub(r"[^\d.]", "", v_str.strip())
    if not clean:
        return (0,)
    try:
        return tuple(int(p) for p in clean.split(".") if p)
    except ValueError:
        return (0,)


def _is_safe_rel_path(path_str: str) -> bool:
    if not path_str or not isinstance(path_str, str) or "\0" in path_str:
        return False
    norm = path_str.strip().replace("\\", "/")
    if not norm or norm.startswith("/") or (len(norm) > 1 and norm[1] == ":"):
        return False
    return ".." not in norm.split("/")


def _link_or_copy_file(src: Path, dst: Path) -> bool:
    """Hardlink an immutable file on NTFS with shutil.copy2 fallback across volumes."""
    dst.parent.mkdir(parents=True, exist_ok=True)
    if dst.exists() or dst.is_symlink():
        dst.unlink()
    try:
        os.link(src, dst)
        return True
    except OSError:
        shutil.copy2(src, dst)
        return False


def _log_launcher_warning(install_root: Path, msg: str) -> None:
    logger.warning(msg)
    try:
        log_dir = install_root / "logs"
        log_dir.mkdir(parents=True, exist_ok=True)
        with open(log_dir / "launcher_error.log", "a", encoding="utf-8") as fp:
            fp.write(f"[{datetime.datetime.now().isoformat()}] {msg}\n")
    except Exception:
        pass


def parse_wait_for_pid_args(argv: List[str]) -> Tuple[Optional[int], List[str]]:
    """Extract --wait-for-pid <pid> (or --wait-for-pid=<pid>) and return remaining args."""
    wait_pid: Optional[int] = None
    filtered: List[str] = []
    idx = 0
    while idx < len(argv):
        arg = argv[idx]
        if arg == "--wait-for-pid" and idx + 1 < len(argv):
            raw_pid = argv[idx + 1].strip()
            if raw_pid.isdigit():
                wait_pid = int(raw_pid)
            idx += 2
            continue
        if arg.startswith("--wait-for-pid="):
            raw_pid = arg.split("=", 1)[1].strip()
            if raw_pid.isdigit():
                wait_pid = int(raw_pid)
            idx += 1
            continue
        filtered.append(arg)
        idx += 1
    return wait_pid, filtered


def wait_for_process_exit(pid: int, timeout_sec: float = 15.0) -> bool:
    """Wait deterministically for parent process PID to exit (Rule 5)."""
    if pid <= 0 or pid == os.getpid():
        return True

    if sys.platform == "win32":
        try:
            import ctypes

            SYNCHRONIZE = 0x00100000
            WAIT_OBJECT_0 = 0x00000000
            kernel32 = ctypes.windll.kernel32
            handle = kernel32.OpenProcess(SYNCHRONIZE, False, int(pid))
            if not handle:
                return True
            try:
                res = kernel32.WaitForSingleObject(handle, int(max(0.0, timeout_sec) * 1000))
                return res == WAIT_OBJECT_0
            finally:
                kernel32.CloseHandle(handle)
        except Exception as exc:
            logger.debug("Win32 WaitForSingleObject fallback for pid=%d: %s", pid, exc)

    deadline = time.monotonic() + max(0.0, timeout_sec)
    while time.monotonic() < deadline:
        try:
            os.kill(pid, 0)
        except OSError:
            return True
        time.sleep(0.1)
    return False


def _install_archive_atomically(
    install_root: Path,
    pkg_path: Path,
    expected_sha256: str,
    expected_size: int,
    active_ver: str,
) -> bool:
    """Stage a .mpdelta or .mpupdate archive via hardlinks, verify manifest ONCE, and swap current.json."""
    if not pkg_path.is_file():
        raise FileNotFoundError(f"Cached package missing: {pkg_path}")
    if expected_size > 0 and pkg_path.stat().st_size != expected_size:
        raise RuntimeError(f"Package size mismatch for {pkg_path.name}")
    if expected_sha256 and compute_sha256(pkg_path) != expected_sha256.lower():
        raise RuntimeError(f"Package SHA-256 mismatch for {pkg_path.name}")

    apps_dir = install_root / "apps"
    staging_root = install_root / ".staging"
    is_delta = False
    delta_base = ""
    delta_files_set: set[str] = set()

    with zipfile.ZipFile(pkg_path, "r") as zf:
        infos = zf.infolist()
        if len(infos) > MAX_EXTRACTED_FILES:
            raise RuntimeError("Archive exceeds maximum file entry count.")
        total_uncompressed = 0
        for inf in infos:
            if not _is_safe_rel_path(inf.filename):
                raise RuntimeError(f"Unsafe archive entry: {inf.filename}")
            if (inf.external_attr >> 16) & 0o120000 == 0o120000:
                raise RuntimeError(f"Symlink forbidden in archive: {inf.filename}")
            total_uncompressed += inf.file_size
            if total_uncompressed > MAX_EXTRACTED_BYTES:
                raise RuntimeError("Archive exceeds uncompressed size ceiling.")

        names = zf.namelist()
        if "manifest.json" not in names:
            raise RuntimeError("Missing manifest.json in update package.")
        manifest_data = json.loads(zf.read("manifest.json").decode("utf-8"))
        target_ver = str(manifest_data.get("version") or "").strip()
        if not target_ver or _parse_ver_tuple(target_ver) <= _parse_ver_tuple(active_ver):
            return False

        manifest_files = manifest_data.get("files")
        if not isinstance(manifest_files, dict):
            raise RuntimeError("Invalid manifest files map.")
        manifest_keys = {k.replace("\\", "/"): v for k, v in manifest_files.items()}
        entrypoint = str(manifest_data.get("entrypoint") or "SSBOM_Portable.exe")
        if not _is_safe_rel_path(entrypoint):
            raise RuntimeError(f"Unsafe entrypoint: {entrypoint}")

        if "delta_meta.json" in names:
            is_delta = True
            d_meta = json.loads(zf.read("delta_meta.json").decode("utf-8"))
            if not isinstance(d_meta, dict) or d_meta.get("package_type") != "delta":
                raise RuntimeError("Invalid delta_meta.json.")
            delta_base = str(d_meta.get("base_version") or "").strip()
            raw_df = d_meta.get("delta_files")
            if not delta_base or not isinstance(raw_df, list):
                raise RuntimeError("Delta metadata missing base_version or delta_files.")
            for df in raw_df:
                if not isinstance(df, str) or not _is_safe_rel_path(df):
                    raise RuntimeError(f"Unsafe delta file path: {df}")
                norm_df = df.replace("\\", "/")
                if norm_df not in manifest_keys:
                    raise RuntimeError(f"Delta file not in target manifest: {norm_df}")
                delta_files_set.add(norm_df)

        staged_dir = staging_root / target_ver
        if staged_dir.exists():
            shutil.rmtree(staged_dir, ignore_errors=True)
        staged_dir.mkdir(parents=True, exist_ok=True)

        try:
            if is_delta:
                base_dir = (apps_dir / delta_base).resolve()
                if not (base_dir / "manifest.json").is_file():
                    raise RuntimeError(f"Base version {delta_base} missing at {base_dir}")
                for rel_k in manifest_keys:
                    if rel_k in delta_files_set:
                        continue
                    src_p = (base_dir / rel_k).resolve()
                    src_p.relative_to(base_dir)
                    if not src_p.is_file():
                        raise RuntimeError(f"Missing unchanged base file: {rel_k}")
                    dst_p = (staged_dir / rel_k).resolve()
                    dst_p.relative_to(staged_dir.resolve())
                    _link_or_copy_file(src_p, dst_p)

            for inf in infos:
                rel_clean = inf.filename.replace("\\", "/")
                dest_p = (staged_dir / rel_clean).resolve()
                dest_p.relative_to(staged_dir.resolve())
                if inf.is_dir():
                    dest_p.mkdir(parents=True, exist_ok=True)
                    continue
                dest_p.parent.mkdir(parents=True, exist_ok=True)
                with zf.open(inf, "r") as s_fp, open(dest_p, "wb") as d_fp:
                    while chunk := s_fp.read(CHUNK_BYTES):
                        d_fp.write(chunk)

            if is_delta:
                (staged_dir / "delta_meta.json").unlink(missing_ok=True)

            # Verify 100% of files against target manifest.json strictly ONCE before promotion (Rule 3)
            actual_rels = {
                rel
                for p in staged_dir.rglob("*")
                if p.is_file()
                for rel in [p.relative_to(staged_dir).as_posix()]
                if rel != "manifest.json"
            }
            if actual_rels != set(manifest_keys.keys()):
                raise RuntimeError("Staged file set does not match manifest inventory.")
            for rel_k, spec in manifest_keys.items():
                f_p = staged_dir / rel_k
                exp_sz = int(spec.get("size", -1))
                exp_sha = str(spec.get("sha256") or "").lower()
                if f_p.stat().st_size != exp_sz or compute_sha256(f_p) != exp_sha:
                    raise RuntimeError(f"Integrity mismatch on staged file: {rel_k}")

            manifest_sha = compute_sha256(staged_dir / "manifest.json")
            final_app_dir = apps_dir / target_ver
            apps_dir.mkdir(parents=True, exist_ok=True)
            if final_app_dir.exists():
                shutil.rmtree(final_app_dir, ignore_errors=True)
            try:
                os.replace(str(staged_dir), str(final_app_dir))
            except OSError:
                shutil.move(str(staged_dir), str(final_app_dir))
        except Exception:
            shutil.rmtree(staged_dir, ignore_errors=True)
            raise

    curr_json = install_root / "current.json"
    prev_json = install_root / "previous.json"
    if curr_json.is_file():
        tmp_prev = prev_json.with_suffix(".tmp")
        shutil.copy2(curr_json, tmp_prev)
        tmp_prev.replace(prev_json)

    new_pointer = {
        "active_version": target_ver,
        "entrypoint": f"apps/{target_ver}/{entrypoint}",
        "manifest_sha256": manifest_sha,
        "updated_at": datetime.datetime.now(datetime.timezone.utc).isoformat() + "Z",
    }
    tmp_curr = curr_json.with_suffix(".tmp")
    with open(tmp_curr, "w", encoding="utf-8") as fp:
        json.dump(new_pointer, fp, indent=2)
    tmp_curr.replace(curr_json)
    logger.info("Auto-promoted pending update to v%s cleanly before launch!", target_ver)
    return True


def apply_pending_update_if_ready(install_root: Path) -> bool:
    """Apply .updates/pending_update.json seamlessly on startup (~1-2s) with Fail-Closed fallback."""
    marker_path = install_root / ".updates" / "pending_update.json"
    if not marker_path.is_file():
        return False

    try:
        pending = json.loads(marker_path.read_text(encoding="utf-8"))
        if not isinstance(pending, dict):
            marker_path.unlink(missing_ok=True)
            return False

        curr_json = install_root / "current.json"
        active_ver = "0.0.0"
        if curr_json.is_file():
            active_ver = str(json.loads(curr_json.read_text(encoding="utf-8")).get("active_version") or "0.0.0")

        target_ver = str(pending.get("version") or "").strip()
        if not target_ver or _parse_ver_tuple(target_ver) <= _parse_ver_tuple(active_ver):
            marker_path.unlink(missing_ok=True)
            return False

        pkg_path = Path(str(pending.get("package_path") or ""))
        pkg_sha = str(pending.get("package_sha256") or "")
        pkg_size = int(pending.get("package_size") or 0)

        try:
            ok = _install_archive_atomically(install_root, pkg_path, pkg_sha, pkg_size, active_ver)
            marker_path.unlink(missing_ok=True)
            return ok
        except Exception as primary_exc:
            fb_name = str(pending.get("fallback_package_name") or "").strip()
            fb_sha = str(pending.get("fallback_package_sha256") or "").strip()
            fb_size = int(pending.get("fallback_package_size") or 0)
            src_loc = str(pending.get("source_location") or "").strip()
            if pending.get("is_delta") and fb_name and fb_sha and fb_size > 0 and src_loc and _is_safe_rel_path(fb_name):
                _log_launcher_warning(
                    install_root,
                    f"Delta update v{target_ver} failed ({primary_exc}); attempting full fallback {fb_name}",
                )
                fb_dest = install_root / ".updates" / "downloads" / fb_name
                fb_dest.parent.mkdir(parents=True, exist_ok=True)
                if not fb_dest.is_file() or compute_sha256(fb_dest) != fb_sha.lower():
                    part = fb_dest.with_suffix(fb_dest.suffix + ".part")
                    if src_loc.startswith(("http://", "https://")):
                        url = src_loc.rstrip("/") + "/" + fb_name
                        with urllib.request.urlopen(url, timeout=30) as r, open(part, "wb") as out_f:
                            shutil.copyfileobj(r, out_f, CHUNK_BYTES)
                    else:
                        shutil.copy2(Path(src_loc) / fb_name, part)
                    part.replace(fb_dest)
                ok = _install_archive_atomically(install_root, fb_dest, fb_sha, fb_size, active_ver)
                marker_path.unlink(missing_ok=True)
                return ok
            raise primary_exc
    except Exception as exc:
        _log_launcher_warning(install_root, f"Pending update skipped cleanly (keeping active version): {exc}")
        try:
            marker_path.unlink(missing_ok=True)
        except Exception:
            pass
        return False


class LauncherResolver:
    """Resolves active application pointer from current.json and verifies integrity."""

    def __init__(self, install_root: Path) -> None:
        self.install_root = Path(install_root).resolve()
        self.current_json_path = self.install_root / "current.json"

    def resolve(self) -> tuple[Path, str]:
        """Resolve entrypoint path and active version after cryptographic integrity check."""
        if not self.current_json_path.is_file():
            raise RuntimeError(f"Missing pointer file 'current.json' in {self.install_root}")

        try:
            with open(self.current_json_path, "r", encoding="utf-8") as fp:
                pointer_data: Dict[str, Any] = json.load(fp)
        except Exception as exc:
            raise RuntimeError(f"Could not parse current.json: {exc}") from exc

        active_version = pointer_data.get("active_version")
        entrypoint_rel = pointer_data.get("entrypoint")
        expected_manifest_sha = (pointer_data.get("manifest_sha256") or "").lower()

        if not active_version or not entrypoint_rel:
            raise RuntimeError("current.json missing 'active_version' or 'entrypoint'")

        app_dir = self.install_root / "apps" / active_version
        manifest_path = app_dir / "manifest.json"

        if not manifest_path.is_file():
            raise RuntimeError(f"Active version manifest not found: {manifest_path}")

        if expected_manifest_sha:
            actual_manifest_sha = compute_sha256(manifest_path)
            if actual_manifest_sha != expected_manifest_sha:
                raise RuntimeError(
                    f"Integrity check failed: manifest SHA-256 mismatch!\n"
                    f"Expected: {expected_manifest_sha}\n"
                    f"Actual:   {actual_manifest_sha}"
                )

        entry_path = (self.install_root / entrypoint_rel).resolve()
        if not entry_path.is_file():
            alt_entry = (app_dir / entrypoint_rel).resolve()
            if alt_entry.is_file():
                entry_path = alt_entry
            else:
                raise RuntimeError(f"Entrypoint file does not exist: {entry_path}")

        return entry_path, active_version


def get_python_executable() -> str:
    """Find python interpreter, avoiding frozen executable recursion."""
    if not getattr(sys, "frozen", False):
        return sys.executable
    py_path = shutil.which("py") or shutil.which("python")
    if py_path:
        return py_path
    return "py"


def main() -> int:
    """Launcher main entrypoint."""
    if getattr(sys, "frozen", False):
        install_root = Path(sys.executable).resolve().parent
    else:
        install_root = Path(__file__).resolve().parent
        if install_root.name == "scripts":
            install_root = install_root.parent

    if "SSBOM_INSTALL_ROOT" in os.environ:
        install_root = Path(os.environ["SSBOM_INSTALL_ROOT"]).resolve()

    wait_pid, forward_args = parse_wait_for_pid_args(sys.argv[1:])
    if wait_pid is not None:
        logger.info("Waiting for previous instance PID %d to exit...", wait_pid)
        wait_for_process_exit(wait_pid, timeout_sec=15.0)

    if "--health-check" not in forward_args:
        apply_pending_update_if_ready(install_root)

    resolver = LauncherResolver(install_root)

    try:
        entrypoint_path, active_ver = resolver.resolve()
    except Exception as exc:
        logger.error("Failed to resolve active application: %s", exc)
        _log_launcher_warning(install_root, f"Launcher error:\n{exc}")
        print(f"[LAUNCHER ERROR] {exc}", file=sys.stderr)
        return 1

    python_bin = get_python_executable()

    if "--health-check" in forward_args:
        logger.info("Health check requested for active version %s.", active_ver)
        if entrypoint_path.suffix.lower() == ".py":
            cmd = [python_bin, str(entrypoint_path), "--health-check"]
        else:
            cmd = [str(entrypoint_path), "--health-check"]

        res = subprocess.run(cmd, cwd=str(install_root))
        if res.returncode == 0:
            print(f"[OK] SSBOM_Launcher: active version {active_ver} health check passed.")
            return 0
        print(f"[FAIL] SSBOM_Launcher: health check returned code {res.returncode}", file=sys.stderr)
        return res.returncode

    logger.info("Launching SSBOM Manager version %s (%s)...", active_ver, entrypoint_path.name)
    if entrypoint_path.suffix.lower() == ".py":
        cmd = [python_bin, str(entrypoint_path)] + forward_args
    else:
        cmd = [str(entrypoint_path)] + forward_args

    proc = subprocess.run(cmd, cwd=str(install_root))
    return proc.returncode


if __name__ == "__main__":
    sys.exit(main())
