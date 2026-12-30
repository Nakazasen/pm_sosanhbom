"""Thread-safe local-first dual-write SQLite mixin shared by Master Data managers.

Eliminates duplicate SQLite connection/backup/retry/cache-freshness infrastructure
between `MemberDatabaseManager` and `BOMFilterManager`, serializes concurrent
`sqlite3.backup()` calls on the shared local cache via per-path `RLock`, and
prevents SMB write-lock stalls during app startup when local cache is warm.
"""

from __future__ import annotations

from contextlib import contextmanager
import logging
import os
from pathlib import Path
import random
import sqlite3
import threading
import time
from typing import Any, Callable, Sequence

from src.core.path_utils import (
    is_unc_path,
    is_unc_path_accessible,
    resolve_accessible_unc_path,
    safe_exists,
)

logger = logging.getLogger(__name__)

_PATH_LOCKS_GUARD = threading.Lock()
_PATH_LOCKS: dict[str, threading.RLock] = {}


def get_db_path_lock(db_path: Path | str) -> threading.RLock:
    """Return a shared re-entrant lock keyed by normalized database path."""
    key = str(Path(db_path)).lower()
    with _PATH_LOCKS_GUARD:
        lock = _PATH_LOCKS.get(key)
        if lock is None:
            lock = threading.RLock()
            _PATH_LOCKS[key] = lock
        return lock


class DualWriteSqliteMixin:
    """Mixin providing thread-safe Local-First reads and Remote+Local dual writes."""

    remote_db_path: Path
    local_cache_path: Path
    is_test_dir: bool
    _remote_check_cache: bool | None
    _remote_check_time: float
    _last_cache_sync_time: float

    def _init_dual_write_state(self) -> None:
        self._db_lock = threading.RLock()
        self._bg_sync_inflight = False

    def is_remote_available(self) -> bool:
        """Check if remote UNC share or directory is accessible with 15s caching."""
        lock = getattr(self, "_db_lock", None)
        if lock is None:
            self._init_dual_write_state()
            lock = self._db_lock

        with lock:
            now = time.time()
            if self._remote_check_cache is not None and (now - self._remote_check_time < 15.0):
                return self._remote_check_cache

            is_avail = False
            try:
                parent_dir = self.remote_db_path.parent
                if is_unc_path(parent_dir):
                    resolved_parent = resolve_accessible_unc_path(parent_dir, timeout=0.5)
                    if resolved_parent:
                        if str(resolved_parent).lower() != str(parent_dir).lower():
                            self.remote_db_path = Path(resolved_parent) / self.remote_db_path.name
                        is_avail = safe_exists(resolved_parent)
                elif is_unc_path_accessible(parent_dir, timeout=0.5):
                    is_avail = safe_exists(parent_dir)
            except Exception:
                is_avail = False

            self._remote_check_cache = is_avail
            self._remote_check_time = now
            return is_avail

    def _local_cache_has_tables(self, required_tables: Sequence[str]) -> bool:
        """Return True if local cache DB exists and contains every required table."""
        if not safe_exists(self.local_cache_path):
            return False
        path_lock = get_db_path_lock(self.local_cache_path)
        with path_lock:
            try:
                with self._get_connection(self.local_cache_path) as conn:
                    rows = conn.execute(
                        "SELECT name FROM sqlite_master WHERE type='table';"
                    ).fetchall()
                    present = {str(r[0]) for r in rows}
                    return all(t_name in present for t_name in required_tables)
            except Exception as exc:
                logger.debug("Local cache table check failed (%s): %s", self.local_cache_path, exc)
                return False

    def _schedule_async_cache_refresh(self) -> None:
        """Refresh local cache from remote SMB DB off the UI thread (no-op under pytest)."""
        if os.environ.get("PYTEST_CURRENT_TEST"):
            return
        lock = getattr(self, "_db_lock", None)
        if lock is None:
            self._init_dual_write_state()
            lock = self._db_lock
        with lock:
            if self._bg_sync_inflight:
                return
            self._bg_sync_inflight = True

        def _bg_worker() -> None:
            try:
                self._ensure_cache_fresh(force=True)
            except Exception as exc:
                logger.debug("Background SQLite cache refresh skipped: %s", exc)
            finally:
                with lock:
                    self._bg_sync_inflight = False

        threading.Thread(target=_bg_worker, name="ssbom-db-sync", daemon=True).start()

    def _ensure_cache_fresh(self, force: bool = False) -> None:
        """Ensure local cache is up-to-date with remote DB using thread-safe throttled mtime check."""
        path_lock = get_db_path_lock(self.local_cache_path)
        with path_lock:
            now = time.time()
            throttle = 0.0 if (self.is_test_dir and not is_unc_path(self.remote_db_path)) else 30.0
            if not force and (now - self._last_cache_sync_time < throttle):
                return
            self._last_cache_sync_time = now

            if not self.is_remote_available():
                return

            remote_path = self.remote_db_path
            if remote_path == self.local_cache_path or not safe_exists(remote_path):
                return

            try:
                if not safe_exists(self.local_cache_path):
                    self._safe_backup_db(remote_path, self.local_cache_path)
                    return

                r_mtime = remote_path.stat().st_mtime
                l_mtime = self.local_cache_path.stat().st_mtime
                if r_mtime > l_mtime:
                    logger.debug("Remote DB is newer (%.1f > %.1f), syncing cache...", r_mtime, l_mtime)
                    self._safe_backup_db(remote_path, self.local_cache_path)
            except Exception as exc:
                logger.debug("Error checking cache freshness: %s", exc)

    def get_active_db_path(self) -> tuple[Path, bool]:
        """Return (active_path, is_remote_connected)."""
        if self.is_remote_available():
            return self.remote_db_path, True
        return self.local_cache_path, False

    def get_read_db_path(self, force_refresh: bool = False) -> Path:
        """Return local cache path for local-first zero-latency read access."""
        self._ensure_cache_fresh(force=force_refresh)
        if safe_exists(self.local_cache_path):
            return self.local_cache_path
        active_path, _ = self.get_active_db_path()
        return active_path

    def _sync_to_local_cache(self, source_path: Path, *, force: bool = False) -> None:
        """Sync remote database file to local cache safely under per-path lock."""
        path_lock = get_db_path_lock(self.local_cache_path)
        with path_lock:
            try:
                if source_path != self.local_cache_path and safe_exists(source_path):
                    should_sync = True
                    if not force and safe_exists(self.local_cache_path):
                        try:
                            should_sync = source_path.stat().st_mtime > self.local_cache_path.stat().st_mtime
                        except OSError:
                            should_sync = False
                    if should_sync:
                        self._safe_backup_db(source_path, self.local_cache_path)
            except Exception as ex:
                logger.warning("Could not sync remote DB to local cache: %s", ex)

    @staticmethod
    def _safe_backup_db(src_path: Path, dst_path: Path) -> bool:
        """Safely copy live SQLite database using sqlite3 online backup API under per-path lock."""
        if not safe_exists(src_path):
            return False
        path_lock = get_db_path_lock(dst_path)
        with path_lock:
            src_conn = None
            dst_conn = None
            try:
                dst_path.parent.mkdir(parents=True, exist_ok=True)
                src_conn = sqlite3.connect(str(src_path), timeout=10.0)
                dst_conn = sqlite3.connect(str(dst_path), timeout=10.0)
                src_conn.backup(dst_conn)
                return True
            except Exception as exc:
                logger.debug("Safe SQLite backup skipped: %s", exc)
                return False
            finally:
                if src_conn is not None:
                    try:
                        src_conn.close()
                    except Exception:
                        pass
                if dst_conn is not None:
                    try:
                        dst_conn.close()
                    except Exception:
                        pass

    @contextmanager
    def _get_connection(self, db_path: Path):
        """Open an SQLite connection with 30s busy timeout and guaranteed clean closure."""
        db_path.parent.mkdir(parents=True, exist_ok=True)
        conn = sqlite3.connect(str(db_path), timeout=30.0)
        conn.row_factory = sqlite3.Row
        try:
            conn.execute("PRAGMA busy_timeout = 30000;")
            yield conn
        finally:
            try:
                conn.close()
            except Exception:
                pass

    @contextmanager
    def _write_transaction(self, db_path: Path):
        """Open an SQLite write transaction using BEGIN IMMEDIATE to avoid upgrade deadlocks."""
        db_path.parent.mkdir(parents=True, exist_ok=True)
        conn = sqlite3.connect(str(db_path), timeout=30.0, isolation_level=None)
        conn.row_factory = sqlite3.Row
        try:
            conn.execute("PRAGMA busy_timeout = 30000;")
            conn.execute("BEGIN IMMEDIATE;")
            yield conn
            conn.execute("COMMIT;")
        except Exception:
            try:
                conn.execute("ROLLBACK;")
            except Exception:
                pass
            raise
        finally:
            try:
                conn.close()
            except Exception:
                pass

    last_write_used_fallback: bool = False

    def _execute_dual_write(
        self,
        write_action: Callable[[sqlite3.Connection], Any],
        operation_name: str = "ghi dữ liệu",
    ) -> tuple[bool, Any, bool]:
        """Execute write_action(conn) on remote (with jitter retry) and sync local cache.

        When remote write succeeds, the local cache is updated via SQLite online backup
        so AUTOINCREMENT primary keys and row state stay 1-to-1 identical across NAS and
        local cache. Falls back to writing locally only when remote is unavailable.

        Returns:
            (success: bool, result_or_error_msg: Any, used_fallback: bool)
        """
        path_lock = get_db_path_lock(self.local_cache_path)
        with path_lock:
            remote_path, is_remote = self.get_active_db_path()
            used_fallback = False
            remote_wrote = False
            result = None

            # 1. Write to remote if available
            if is_remote and remote_path != self.local_cache_path:
                max_retries = 5
                for attempt in range(max_retries):
                    try:
                        with self._write_transaction(remote_path) as conn:
                            result = write_action(conn)
                        remote_wrote = True
                        break
                    except sqlite3.IntegrityError as int_err:
                        self.last_write_used_fallback = False
                        return False, str(int_err), False
                    except LookupError as lk_err:
                        self.last_write_used_fallback = False
                        return False, str(lk_err), False
                    except sqlite3.OperationalError as op_err:
                        err_str = str(op_err).lower()
                        if ("locked" in err_str or "busy" in err_str) and attempt < max_retries - 1:
                            delay = 0.04 * (1.5 ** attempt) + random.uniform(0.01, 0.06)
                            logger.warning(
                                "Remote DB locked during %s, retrying in %.3fs (attempt %d/%d)...",
                                operation_name,
                                delay,
                                attempt + 1,
                                max_retries,
                            )
                            time.sleep(delay)
                            continue
                        logger.warning("Remote DB write failed after retries: %s; falling back to local cache.", op_err)
                        used_fallback = True
                        break
                    except Exception as ex:
                        logger.warning("Remote write error: %s; falling back to local cache.", ex)
                        used_fallback = True
                        break

            # 2. Mirror remote state into local cache (preserves exact AUTOINCREMENT IDs),
            #    or execute directly on local cache when offline / fallback triggered.
            local_synced = False
            if remote_wrote and not used_fallback and remote_path != self.local_cache_path:
                local_synced = self._safe_backup_db(remote_path, self.local_cache_path)

            if not local_synced:
                try:
                    with self._write_transaction(self.local_cache_path) as conn:
                        local_res = write_action(conn)
                        if result is None:
                            result = local_res
                except (sqlite3.IntegrityError, LookupError) as replay_err:
                    if not remote_wrote:
                        self.last_write_used_fallback = used_fallback
                        return False, str(replay_err), used_fallback
                    # The shared DB already holds the change; only this cache is behind and will resync.
                    logger.warning("Local cache is behind the shared DB after %s: %s", operation_name, replay_err)
                except Exception as local_err:
                    logger.error("Local cache dual-write error: %s", local_err)
                    if used_fallback and result is None:
                        self.last_write_used_fallback = used_fallback
                        return False, f"Lỗi ghi dữ liệu cục bộ: {local_err}", used_fallback

            self.last_write_used_fallback = used_fallback
            if used_fallback:
                logger.warning(
                    "Dual-write '%s' fell back to local cache only; changes are not yet persisted to NAS.",
                    operation_name,
                )
            self._last_cache_sync_time = time.time()
            return True, result, used_fallback
