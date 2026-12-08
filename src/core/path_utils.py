"""Path and Environment Utility Module for SSBOM.

Provides centralized, robust path resolution and safe filesystem operations
to prevent unhandled OS errors (e.g. BitLocker drive locks, missing drives,
network SMB disconnects) across dev, portable, and installed environments.
"""

from __future__ import annotations

import atexit
import hashlib
import json
import logging
import os
from pathlib import Path
import shutil
import socket
import sys
import tempfile
from typing import Any, Optional

logger = logging.getLogger(__name__)

# ---------------------------------------------------------------------------
# Global Runtime Patch for Python 3.13+ Pathlib BitLocker / Device Lock Handling
# ---------------------------------------------------------------------------
# Python 3.13 introduces pathlib._abc where Path.exists(), is_file(), is_dir()
# catch only errors listed in _IGNORED_WINERRORS. BitLocker volume locked
# (WinError -2144272384 / 0x80310000 / ERROR_FVE_LOCKED_VOLUME) and device not ready
# are not in the standard library tuple, causing unhandled OSError crashes.
# Patching this tuple guarantees that all Path.exists() calls across all libraries
# and codebase return False cleanly instead of crashing the process.
try:
    import pathlib._abc
    if hasattr(pathlib._abc, "_IGNORED_WINERRORS"):
        _extra_winerrors = (-2144272384, 0x80310000, 21, 433)
        _curr = tuple(pathlib._abc._IGNORED_WINERRORS)
        pathlib._abc._IGNORED_WINERRORS = _curr + tuple(w for w in _extra_winerrors if w not in _curr)
except Exception:
    pass


def safe_exists(path: Path | str | None) -> bool:
    """Safely check if a path exists, catching BitLocker and OS errors.

    Guards against:
    - Empty string or whitespace (which Path('') resolves to Path('.'), giving True)
    - OSError: [WinError -2144272384] Drive is locked by BitLocker Drive Encryption
    - OSError: [WinError 21] The device is not ready
    - PermissionError, FileNotFoundError, ValueError
    """
    if path is None:
        return False
    p_str = str(path).strip()
    if not p_str:
        return False
    try:
        p = Path(p_str)
        return p.exists()
    except (OSError, ValueError):
        return False


def safe_is_file(path: Path | str | None) -> bool:
    """Safely check if a path is an existing regular file."""
    if path is None:
        return False
    p_str = str(path).strip()
    if not p_str:
        return False
    try:
        p = Path(p_str)
        return p.is_file()
    except (OSError, ValueError):
        return False


def safe_is_dir(path: Path | str | None) -> bool:
    """Safely check if a path is an existing directory."""
    if path is None:
        return False
    p_str = str(path).strip()
    if not p_str:
        return False
    try:
        p = Path(p_str)
        return p.is_dir()
    except (OSError, ValueError):
        return False


import threading
import time

_UNC_CACHE_TTL_SECONDS = 15.0
_MAX_PENDING_UNC_PROBES = 16
_unc_cache_lock = threading.Lock()
_unc_host_cache: dict[str, tuple[bool, float]] = {}
_unc_host_inflight: dict[str, threading.Event] = {}


def clear_unc_host_cache() -> None:
    """Clear cached UNC host reachability results (useful for retries and tests)."""
    with _unc_cache_lock:
        _unc_host_cache.clear()


def _extract_unc_parts(path: Path | str | None) -> list[str] | None:
    """Return non-empty UNC path components [host, share, ...] or None for non-UNC paths."""
    if path is None:
        return None
    p_str = str(path).strip().strip('"').strip("'")
    if not p_str:
        return None
    p_norm = p_str.replace("/", "\\")
    if p_norm.lower().startswith("\\\\?\\unc\\"):
        return [part for part in p_norm[8:].split("\\") if part]
    if p_norm.startswith("\\\\?\\") or p_norm.startswith("\\\\.\\"):
        return None
    if p_norm.startswith("\\\\"):
        return [part for part in p_norm.lstrip("\\").split("\\") if part]
    return None


def is_unc_path(path: Path | str | None) -> bool:
    """Return True if path uses UNC syntax (e.g. \\\\server\\share\\...)."""
    return _extract_unc_parts(path) is not None


def is_incomplete_unc_path(path: Path | str | None) -> bool:
    """Return True for partial UNC strings missing a share name (e.g. \\\\ or \\\\fstvn01)."""
    parts = _extract_unc_parts(path)
    return parts is not None and len(parts) < 2


def normalize_cross_factory_unc_path(path: Path | str | None) -> str:
    """Convert short-hostname \\\\fstvn01\\<share>... paths to FQDN \\\\fstvn01.kdtvn.local\\<share>...
    so users across Vietnam, China (KDTCN), and Japan (KDTJP) can access shared folders.
    """
    if path is None:
        return ""
    p_str = str(path).strip()
    if not p_str:
        return ""
    p_clean = p_str.strip('"').strip("'")
    if not p_clean:
        return ""
    p_norm = p_clean.replace("/", "\\")
    parts = _extract_unc_parts(p_norm)
    if parts is not None and len(parts) >= 2 and parts[0].lower() == "fstvn01":
        return _rewrite_unc_host(p_norm, parts[0], "fstvn01.kdtvn.local")
    return p_str


def _rewrite_unc_host(path_str: str, old_host: str, new_host: str) -> str:
    p_norm = path_str.replace("/", "\\")
    if p_norm.lower().startswith("\\\\?\\unc\\"):
        prefix_len = len("\\\\?\\unc\\") + len(old_host)
        return f"\\\\?\\UNC\\{new_host}" + p_norm[prefix_len:]
    stripped = p_norm.lstrip("\\")
    return f"\\\\{new_host}" + stripped[len(old_host) :]


def _probe_unc_host(host: str, timeout: float = 0.3) -> bool:
    """Thread-safe, case-insensitive, bounded TCP/445 reachability probe for a single UNC host."""
    h_clean = host.strip()
    if not h_clean:
        return False
    h_key = h_clean.lower()
    now = time.monotonic()

    with _unc_cache_lock:
        cached = _unc_host_cache.get(h_key)
        if cached is not None and (now - cached[1] < _UNC_CACHE_TTL_SECONDS):
            return cached[0]
        inflight = _unc_host_inflight.get(h_key)
        if inflight is None:
            if len(_unc_host_inflight) >= _MAX_PENDING_UNC_PROBES:
                logger.debug("Skipping UNC probe for %s: too many pending probes", h_clean)
                return False
            ev = threading.Event()
            _unc_host_inflight[h_key] = ev
            should_spawn = True
        else:
            ev = inflight
            should_spawn = False

    if should_spawn:
        def _check(target_host: str = h_clean, cache_key: str = h_key, done_ev: threading.Event = ev) -> None:
            ok = False
            try:
                with socket.create_connection((target_host, 445), timeout=timeout):
                    ok = True
            except Exception:
                ok = False
            finally:
                with _unc_cache_lock:
                    _unc_host_cache[cache_key] = (ok, time.monotonic())
                    if _unc_host_inflight.get(cache_key) is done_ev:
                        _unc_host_inflight.pop(cache_key, None)
                done_ev.set()

        t = threading.Thread(target=_check, name=f"unc-probe-{h_key[:24]}", daemon=True)
        t.start()

    finished = ev.wait(timeout=max(0.01, float(timeout)))
    with _unc_cache_lock:
        if not finished:
            _unc_host_cache[h_key] = (False, time.monotonic())
            return False
        cached_after = _unc_host_cache.get(h_key)
        return bool(cached_after[0]) if cached_after is not None else False


def resolve_accessible_unc_path(path: Path | str | None, timeout: float = 0.3) -> str | None:
    """Resolve a UNC path to a reachable hostname (handling fstvn01 <-> fstvn01.kdtvn.local).

    Returns the normalized path string whose exact host passed TCP/445, or None if the UNC
    path is incomplete (missing share) or unreachable. For non-UNC paths, returns the cleaned
    path if it exists, otherwise None.
    """
    if path is None:
        return None
    p_str = str(path).strip().strip('"').strip("'")
    if not p_str:
        return None
    parts = _extract_unc_parts(p_str)
    if parts is None:
        return p_str if safe_exists(p_str) else None
    if len(parts) < 2:
        return None

    host = parts[0]
    host_low = host.lower()
    p_norm = p_str.replace("/", "\\")

    candidates: list[tuple[str, str]] = [(host, p_norm)]
    if host_low == "fstvn01":
        fqdn_path = normalize_cross_factory_unc_path(p_norm)
        candidates.append(("fstvn01.kdtvn.local", fqdn_path))
    elif host_low == "fstvn01.kdtvn.local":
        short_path = _rewrite_unc_host(p_norm, host, "fstvn01")
        candidates.append(("fstvn01", short_path))

    for cand_host, cand_path in candidates:
        if _probe_unc_host(cand_host, timeout=timeout):
            return cand_path
    return None


def is_unc_path_accessible(path: Path | str | None, timeout: float = 0.3) -> bool:
    """Fast pre-flight network reachability test for UNC paths.

    Prevents Windows SMB and DNS from blocking the main GUI thread for seconds
    when a network server is offline, unreachable, or only partially typed.

    Rules:
    - Rejects incomplete UNC paths missing a share name (e.g. ``\\\\fstvn01``).
    - Probes the exact host embedded in ``path`` (never reports True for a short
      NetBIOS hostname when only the FQDN responds; callers needing cross-factory
      FQDN fallback should call ``normalize_cross_factory_unc_path()`` or
      ``resolve_accessible_unc_path()``).
    - Deduplicates in-flight probes and caches host status case-insensitively under a lock.
    """
    if path is None:
        return False
    p_str = str(path).strip().strip('"').strip("'")
    if not p_str:
        return False
    parts = _extract_unc_parts(p_str)
    if parts is not None:
        if len(parts) < 2:
            return False
        return _probe_unc_host(parts[0], timeout=timeout)

    return safe_exists(p_str)


def safe_dialog_start_dir(
    path: Path | str | None,
    fallback: Path | str | None = "",
    *,
    allow_filename: bool = False,
    timeout: float = 0.3,
) -> str:
    """Return a safe starting directory (or save file path) for Qt ``QFileDialog.get*``.

    Prevents Win32 ``IFileDialog`` from hanging the UI thread when passed an incomplete,
    slow, or offline UNC path, or a BitLocker-locked local drive.
    """
    def _clean(raw: Path | str | None) -> str:
        if raw is None:
            return ""
        return str(raw).strip().strip('"').strip("'")

    def _resolve_dir(raw_str: str) -> str | None:
        if not raw_str:
            return None
        parts = _extract_unc_parts(raw_str)
        if parts is not None:
            if len(parts) < 2:
                return None
            resolved = resolve_accessible_unc_path(raw_str, timeout=timeout)
            if not resolved:
                return None
            cand = Path(resolved)
            for _ in range(6):
                if safe_is_dir(cand):
                    return str(cand)
                if safe_is_file(cand):
                    return str(cand.parent)
                parent = cand.parent
                if parent == cand:
                    break
                p_parts = _extract_unc_parts(parent)
                if p_parts is None or len(p_parts) < 2:
                    break
                cand = parent
            return None

        cand = Path(raw_str)
        if safe_is_dir(cand):
            return str(cand)
        if safe_is_file(cand):
            return str(cand.parent)
        return None

    def _resolve_save_target(raw_str: str) -> str | None:
        if not raw_str:
            return None
        parts = _extract_unc_parts(raw_str)
        if parts is not None:
            if len(parts) < 2:
                return None
            resolved = resolve_accessible_unc_path(raw_str, timeout=timeout)
            if not resolved:
                return None
            cand = Path(resolved)
            if safe_is_dir(cand.parent):
                return str(cand)
            if safe_is_dir(cand):
                return str(cand)
            return None

        cand = Path(raw_str)
        if safe_is_dir(cand.parent):
            return str(cand)
        if safe_is_dir(cand):
            return str(cand)
        return None

    primary = _clean(path)
    fb_str = _clean(fallback)

    if allow_filename:
        resolved_save = _resolve_save_target(primary)
        if resolved_save:
            return resolved_save
        # Preserve only the suggested leaf filename if primary pointed to an unreachable dir
        filename = ""
        if primary and not is_incomplete_unc_path(primary):
            try:
                leaf = Path(primary).name
                if leaf and "." in leaf and leaf not in (".", ".."):
                    filename = leaf
            except (OSError, ValueError):
                filename = ""
        fb_dir = _resolve_dir(fb_str)
        if fb_dir and filename:
            return str(Path(fb_dir) / filename)
        if filename:
            return filename
        return fb_dir or ""

    resolved_dir = _resolve_dir(primary)
    if resolved_dir:
        return resolved_dir
    fb_dir = _resolve_dir(fb_str)
    if fb_dir:
        return fb_dir
    return ""


def get_app_base_dir() -> Path:
    """Resolve the canonical base directory for the SSBOM application.

    Priority:
    1. SSBOM_BASE_DIR environment variable (if explicitly set and accessible).
    2. If frozen (PyInstaller executable):
       - If placed inside an apps/<version>/ folder (standard autoupdate layout):
         install_root is the great-grandparent (executable.parent.parent.parent).
       - Otherwise:
         install_root is executable.parent.
    3. If running from Python source:
       - Repo root from src/core/path_utils.py -> parents[2].
    4. Fallback to current working directory (Path.cwd()).

    CRITICAL: Never fall back to a hardcoded drive path like 'D:\\Sandbox\\...'
    which crashes with WinError on machines where drive D: is BitLocker locked or missing!
    """
    env_dir = os.environ.get("SSBOM_BASE_DIR")
    if env_dir:
        cand = Path(env_dir)
        if safe_exists(cand):
            return cand.resolve()

    if getattr(sys, "frozen", False):
        exe_path = Path(sys.executable).resolve()
        # Check standard autoupdate structure: <install_root>/apps/<version>/SSBOM_Portable.exe
        try:
            if exe_path.parent.parent.name.lower() == "apps":
                install_root = exe_path.parent.parent.parent
                if safe_exists(install_root):
                    return install_root
        except Exception:
            pass
        return exe_path.parent

    # Source code layout: <repo_root>/src/core/path_utils.py
    try:
        repo_root = Path(__file__).resolve().parents[2]
        if safe_exists(repo_root / "src") or safe_exists(repo_root / "config") or safe_exists(repo_root / "assets"):
            return repo_root
    except Exception:
        pass

    return Path.cwd().resolve()


def get_asset_path(filename: str, base_dir: Path | str | None = None) -> Path | None:
    """Locate an asset file safely across bundled PyInstaller and install directory.

    Guards against BitLocker locked drives and missing folders.

    Args:
        filename: Asset file name (e.g. 'icon.png', 'icon.ico').
        base_dir: Optional explicit base directory.

    Returns:
        Valid Path to the asset file if found, else None.
    """
    candidates: list[Path] = []

    # 1. PyInstaller _MEIPASS (onefile or bundled datas)
    if getattr(sys, "frozen", False) and hasattr(sys, "_MEIPASS"):
        meipass = Path(getattr(sys, "_MEIPASS"))
        candidates.append(meipass / "assets" / filename)
        candidates.append(meipass / filename)

    # 2. Alongside executable (_internal/assets or assets)
    if getattr(sys, "frozen", False):
        exe_dir = Path(sys.executable).resolve().parent
        candidates.append(exe_dir / "_internal" / "assets" / filename)
        candidates.append(exe_dir / "assets" / filename)

    # 3. Base directory candidates
    b_dir = Path(base_dir) if base_dir else get_app_base_dir()
    candidates.append(b_dir / "assets" / filename)
    candidates.append(b_dir / "src" / "gui" / "assets" / filename)

    for cand in candidates:
        if safe_is_file(cand):
            return cand

    return None


# ---------------------------------------------------------------------------
# Unified Runtime Settings & Single Source of Truth for paths.base_dir
# ---------------------------------------------------------------------------

CANONICAL_SO_SANH_FOLDER_NAME = "SO SANH PLM-CTTT-R3"
CANONICAL_SO_SANH_BASE_DIR_UNC = (
    r"\\fstvn01.kdtvn.local\Data\10_Production Engineering Department(製造技術部)\02.製造技術課\PE Dept"
    r"\4A. QUAN LY BOM-TDTK-BOM管理-設計変更\SO SANH PLM-CTTT-R3"
)
_REPO_ROOT_DIR = Path(__file__).resolve().parents[2]
_REPO_SETTINGS_PATH = (_REPO_ROOT_DIR / "config" / "settings.json").resolve()
_USER_FALLBACK_SETTINGS_PATH = Path.home() / ".ssbom" / "config.json"
_PYTEST_CLEANUP_REGISTERED: set[Path] = set()
_PYTEST_CLEANUP_LOCK = threading.Lock()


def _register_pytest_temp_cleanup(root_dir: Path) -> None:
    """Register best-effort atexit cleanup for a pytest process's isolated settings directory."""
    with _PYTEST_CLEANUP_LOCK:
        if root_dir in _PYTEST_CLEANUP_REGISTERED:
            return
        _PYTEST_CLEANUP_REGISTERED.add(root_dir)
        atexit.register(lambda p=root_dir: shutil.rmtree(p, ignore_errors=True))


def is_canonical_so_sanh_root(path: Path | str | None) -> bool:
    """Return True ONLY when the leaf directory itself is 'SO SANH PLM-CTTT-R3'.

    Prevents double-nesting when users paste a specific project subfolder such as
    ``...\\SO SANH PLM-CTTT-R3\\LEO\\DMT_BOM``.
    """
    if path is None:
        return False
    raw = str(path).strip().strip('"').strip("'").rstrip("\\/")
    if not raw:
        return False
    try:
        return Path(raw).name.strip().upper() == CANONICAL_SO_SANH_FOLDER_NAME
    except (OSError, ValueError):
        return False


def get_canonical_default_workspace_dir() -> Path:
    """Return the normalized canonical cross-factory workspace UNC path without network I/O."""
    return Path(normalize_cross_factory_unc_path(CANONICAL_SO_SANH_BASE_DIR_UNC))


def is_protected_repo_settings_path(path: Path | str | None) -> bool:
    """Return True during pytest when path points to the tracked repo config/settings.json."""
    if not os.environ.get("PYTEST_CURRENT_TEST") or path is None:
        return False
    try:
        return Path(path).resolve() == _REPO_SETTINGS_PATH
    except (OSError, ValueError):
        return False


def get_default_settings_path(
    app_dir: Path | str | None = None,
    config_path: Path | str | None = None,
) -> Path:
    """Resolve the local runtime settings.json path (never on UNC, never polluting repo in pytest)."""
    if config_path is not None:
        return Path(config_path)

    if app_dir is not None and str(app_dir).strip() and not is_unc_path(app_dir):
        eff_app_dir = Path(app_dir)
    else:
        eff_app_dir = get_app_base_dir()

    pytest_cur = os.environ.get("PYTEST_CURRENT_TEST", "")
    if pytest_cur:
        try:
            if eff_app_dir.resolve() != _REPO_ROOT_DIR.resolve():
                return eff_app_dir / "config" / "settings.json"
        except (OSError, ValueError):
            pass
        test_node = pytest_cur.rsplit(" (", 1)[0]
        digest = hashlib.sha1(test_node.encode("utf-8", errors="ignore")).hexdigest()[:12]
        pid_root = Path(tempfile.gettempdir()) / f"ssbom_pytest_isolated_{os.getpid()}"
        _register_pytest_temp_cleanup(pid_root)
        return pid_root / digest / "settings.json"

    primary = eff_app_dir / "config" / "settings.json"
    if primary.exists() or not _USER_FALLBACK_SETTINGS_PATH.exists():
        return primary
    return _USER_FALLBACK_SETTINGS_PATH


def get_persisted_workspace_base_dir(
    config_path: Path | str | None = None,
    *,
    app_dir: Path | str | None = None,
    fallback: Path | None = None,
) -> Path | None:
    """Load persisted ``paths.base_dir`` normalized for cross-factory UNC without blocking I/O."""
    target_cfg = get_default_settings_path(app_dir=app_dir, config_path=config_path)
    if not safe_is_file(target_cfg):
        return fallback
    try:
        with open(target_cfg, "r", encoding="utf-8") as fp:
            data = json.load(fp)
    except Exception as exc:
        logger.debug("Could not read paths.base_dir from %s: %s", target_cfg, exc)
        return fallback

    if not isinstance(data, dict):
        return fallback
    paths_sec = data.get("paths")
    if not isinstance(paths_sec, dict):
        return fallback
    raw_val = paths_sec.get("base_dir")
    if not isinstance(raw_val, str):
        return fallback
    clean = raw_val.strip().strip('"').strip("'")
    if not clean or is_incomplete_unc_path(clean):
        return fallback
    normalized = normalize_cross_factory_unc_path(clean) if is_unc_path(clean) else clean
    return Path(normalized)


def save_persisted_workspace_base_dir(
    base_dir: Path | str,
    config_path: Path | str | None = None,
    *,
    app_dir: Path | str | None = None,
    require_accessible: bool = True,
    timeout: float = 0.35,
) -> bool:
    """Validate and atomically persist ``paths.base_dir`` into local runtime settings.json.

    Preserves all unrelated keys in ``settings.json`` and refuses to mutate tracked repo
    ``config/settings.json`` while running under pytest.
    """
    raw = str(base_dir).strip().strip('"').strip("'") if base_dir is not None else ""
    if not raw or is_incomplete_unc_path(raw):
        return False

    value_to_save = normalize_cross_factory_unc_path(raw) if is_unc_path(raw) else raw
    if require_accessible:
        if is_unc_path(raw):
            resolved = resolve_accessible_unc_path(raw, timeout=timeout)
            if not resolved or not safe_is_dir(resolved):
                return False
            value_to_save = normalize_cross_factory_unc_path(resolved)
        elif not safe_is_dir(raw):
            return False

    target_cfg = get_default_settings_path(app_dir=app_dir, config_path=config_path)
    if is_protected_repo_settings_path(target_cfg):
        return False

    data: dict[str, Any] = {}
    if safe_is_file(target_cfg):
        try:
            with open(target_cfg, "r", encoding="utf-8") as fp:
                loaded = json.load(fp)
            if isinstance(loaded, dict):
                data = loaded
        except Exception as exc:
            logger.debug("Could not parse existing settings at %s: %s", target_cfg, exc)
            data = {}

    paths_sec = data.get("paths")
    if not isinstance(paths_sec, dict):
        paths_sec = {}
        data["paths"] = paths_sec

    if paths_sec.get("base_dir") == value_to_save:
        return True

    paths_sec["base_dir"] = value_to_save
    tmp_file = target_cfg.with_name(f".{target_cfg.name}.{os.getpid()}.{threading.get_ident()}.tmp")
    try:
        target_cfg.parent.mkdir(parents=True, exist_ok=True)
        with open(tmp_file, "w", encoding="utf-8") as fp:
            json.dump(data, fp, indent=2, ensure_ascii=False)
        tmp_file.replace(target_cfg)
        logger.debug("Saved paths.base_dir=%s to %s", value_to_save, target_cfg)
        return True
    except Exception as exc:
        logger.warning("Failed to persist paths.base_dir to %s: %s", target_cfg, exc)
        return False
    finally:
        if safe_exists(tmp_file):
            try:
                tmp_file.unlink()
            except OSError:
                pass
