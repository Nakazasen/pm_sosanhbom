"""Lightweight generational background scan runner for Qt GUI widgets.

Moves potentially slow SMB directory traversal and workbook inspection off the
Qt main UI thread using ``QThreadPool`` with monotonic ``generation_id`` tokens
so stale results from superseded keystrokes/refreshes are discarded cleanly.
"""

from __future__ import annotations

from concurrent.futures import ThreadPoolExecutor
import logging
import os
import threading
import time
from typing import Any, Callable, Sequence, TypeVar

from PyQt6.QtCore import QCoreApplication, QObject, QRunnable, Qt, QThread, QThreadPool, pyqtSignal

logger = logging.getLogger(__name__)

_DETACHED_QTHREADS_LOCK = threading.Lock()
_DETACHED_QTHREADS: set[QThread] = set()
_DETACHED_KEEPALIVE: set[QObject] = set()

_UNFINISHED_JOBS_LOCK = threading.Lock()
_unfinished_jobs = 0  # pool jobs that may be writing files; scans that only read are not counted


def _count_unfinished_job(step: int) -> None:
    global _unfinished_jobs
    with _UNFINISHED_JOBS_LOCK:
        _unfinished_jobs += step


def finish_background_jobs(scan_grace_ms: int = 1500) -> None:
    """Before the process ends: let jobs that write files finish, but do not wait for read-only NAS scans."""
    pool = QThreadPool.globalInstance()
    if pool.waitForDone(scan_grace_ms):
        return
    while _unfinished_jobs > 0 and not pool.waitForDone(200):
        pass


def is_qthread_running(thread: QThread | None) -> bool:
    """Safely check QThread.isRunning() without raising RuntimeError on deleted C++ wrappers."""
    if thread is None:
        return False
    try:
        return bool(thread.isRunning())
    except RuntimeError:
        return False


def detach_running_qthread(
    thread: QThread | None,
    *,
    cancel_fn: Callable[[], None] | None = None,
    wait_ms: int = 800,
    signals: Sequence[Any] = (),
    keepalive_objects: Sequence[QObject] = (),
) -> None:
    """Safely stop or detach a QThread so destroying its owning dialog never triggers qFatal.

    - Disconnects any provided signals so late callbacks cannot touch a deleted QWidget.
    - Requests cancellation (`cancel_fn` / `requestInterruption` / `quit`) and waits up to `wait_ms`.
    - If still running after `wait_ms`, reparents to `None` and retains a module-level strong
      reference until `finished` fires, then schedules `deleteLater()`.
    """
    if thread is None:
        return

    for sig in signals:
        try:
            sig.disconnect()
        except Exception:
            pass

    if cancel_fn is not None:
        try:
            cancel_fn()
        except Exception:
            pass

    try:
        is_running = bool(thread.isRunning())
    except RuntimeError:
        return

    if is_running:
        try:
            thread.requestInterruption()
        except Exception:
            pass
        try:
            thread.quit()
        except Exception:
            pass
        if wait_ms > 0:
            try:
                thread.wait(int(wait_ms))
            except Exception:
                pass
        try:
            is_running = bool(thread.isRunning())
        except RuntimeError:
            return

    if is_running:
        try:
            thread.setParent(None)
        except Exception:
            pass
        with _DETACHED_QTHREADS_LOCK:
            _DETACHED_QTHREADS.add(thread)
            for obj in keepalive_objects:
                if obj is not None:
                    _DETACHED_KEEPALIVE.add(obj)

        cleaned = False

        def _on_detached_done(
            *_args: Any,
            t_ref: QThread = thread,
            objs: tuple[QObject, ...] = tuple(keepalive_objects),
        ) -> None:
            nonlocal cleaned
            with _DETACHED_QTHREADS_LOCK:
                if cleaned:
                    return
                cleaned = True
                _DETACHED_QTHREADS.discard(t_ref)
                for obj in objs:
                    _DETACHED_KEEPALIVE.discard(obj)
            for obj in objs:
                try:
                    obj.deleteLater()
                except Exception:
                    pass
            try:
                t_ref.deleteLater()
            except Exception:
                pass

        # Bind directly to the base C++ QThread.finished() 0-arg signal so
        # subclasses shadowing `finished = pyqtSignal(...)` still trigger cleanup
        # on both normal completion and error-path exits.
        connected_finished = False
        try:
            QThread.finished.__get__(thread, QThread).connect(_on_detached_done)
            connected_finished = True
        except Exception:
            try:
                thread.finished.connect(_on_detached_done)
                connected_finished = True
            except Exception:
                pass

        # Close TOCTOU window if thread exited between isRunning() and connect()
        if not connected_finished or not is_qthread_running(thread):
            _on_detached_done()
    else:
        for obj in keepalive_objects:
            if obj is not None:
                try:
                    obj.deleteLater()
                except Exception:
                    pass
        try:
            thread.deleteLater()
        except Exception:
            pass

_T = TypeVar("_T")
_R = TypeVar("_R")


def run_bounded_parallel(
    items: Sequence[_T],
    worker_fn: Callable[[_T], _R],
    *,
    max_workers: int = 6,
    cancel_check: Callable[[], bool] | None = None,
) -> list[_R]:
    """Execute ``worker_fn`` over ``items`` with bounded concurrency while preserving order.

    Designed for high-latency corporate SMB directory & workbook scans where sequential
    I/O across 20–50+ machines stalls for 60–90s. Honors ``cancel_check`` before starting
    each unit of work so superseded background scans exit promptly.
    """
    seq = list(items)
    if not seq:
        return []
    if cancel_check is not None and cancel_check():
        return []

    eff_workers = max(1, min(int(max_workers or 1), len(seq)))
    if eff_workers == 1:
        out: list[_R] = []
        for item in seq:
            if cancel_check is not None and cancel_check():
                break
            out.append(worker_fn(item))
        return out

    def _guarded(item: _T) -> tuple[bool, _R | None]:
        if cancel_check is not None and cancel_check():
            return False, None
        return True, worker_fn(item)

    results: list[_R] = []
    with ThreadPoolExecutor(max_workers=eff_workers, thread_name_prefix="ssbom-scan") as pool:
        futures = [pool.submit(_guarded, item) for item in seq]
        for fut in futures:
            if cancel_check is not None and cancel_check():
                for rem in futures:
                    rem.cancel()
                break
            ok, val = fut.result()
            if ok:
                results.append(val)  # type: ignore[arg-type]
    return results


def should_run_async(explicit: bool | None = None) -> bool:
    """Decide whether a UI scan should execute asynchronously in QThreadPool.

    Callers can always override via ``explicit=True`` / ``explicit=False`` (including
    unit tests exercising real QThreadPool + generation cancellation). Under headless
    pytest runs without an explicit override, defaults to synchronous execution so
    existing sequential UI assertions remain deterministic and race-free.
    """
    if explicit is not None:
        return bool(explicit)
    return not bool(os.environ.get("PYTEST_CURRENT_TEST"))


class _ScanRunnable(QRunnable):
    """Auto-deleted QRunnable whose C++ lifetime is safely managed by QThreadPool."""

    def __init__(
        self,
        gen_id: int,
        fn: Callable[[], Any],
        controller: GenerationalScanController,
        must_finish: bool = False,
    ) -> None:
        super().__init__()
        self._must_finish = must_finish
        # Let QThreadPool own and destroy the C++ QRunnable AFTER run() returns.
        self.setAutoDelete(True)
        self._gen_id = gen_id
        self._fn = fn
        self._controller = controller

    def run(self) -> None:
        ctrl = self._controller
        emitted = False
        try:
            if ctrl.is_stale(self._gen_id):
                return
            result = self._fn()
            if ctrl.is_stale(self._gen_id):
                return
            try:
                ctrl._sig_finished.emit(self._gen_id, result)
                emitted = True
            except RuntimeError:
                pass
        except Exception as exc:
            if not ctrl.is_stale(self._gen_id):
                try:
                    ctrl._sig_failed.emit(self._gen_id, str(exc))
                    emitted = True
                except RuntimeError:
                    pass
        finally:
            ctrl._mark_task_done(self._gen_id, emitted)
            if self._must_finish:
                _count_unfinished_job(-1)


class GenerationalScanController(QObject):
    """Dispatches background scan callables and drops any superseded results."""

    _sig_finished = pyqtSignal(int, object)
    _sig_failed = pyqtSignal(int, str)

    def __init__(self, parent: QObject | None = None) -> None:
        super().__init__(parent)
        self._lock = threading.Lock()
        self._generation: int = 0
        self._disposed: bool = False
        self._active_count: int = 0
        self._callbacks: dict[int, tuple[Callable[[Any], None], Callable[[str], None] | None]] = {}
        self._sig_finished.connect(self._on_finished, Qt.ConnectionType.QueuedConnection)
        self._sig_failed.connect(self._on_failed, Qt.ConnectionType.QueuedConnection)

    @property
    def generation(self) -> int:
        with self._lock:
            return self._generation

    @property
    def is_busy(self) -> bool:
        with self._lock:
            return self._active_count > 0 or bool(self._callbacks)

    def is_stale(self, gen_id: int) -> bool:
        with self._lock:
            return self._disposed or gen_id != self._generation

    def next_generation(self) -> int:
        """Advance the monotonic generation token, invalidating any earlier in-flight scan."""
        with self._lock:
            self._generation += 1
            self._callbacks.clear()
            return self._generation

    def cancel(self) -> int:
        """Cancel pending deliveries without blocking the UI thread."""
        return self.next_generation()

    def dispose(self) -> None:
        """Mark controller closed so no future worker callback touches the owning widget."""
        with self._lock:
            self._disposed = True
            self._generation += 1
            self._callbacks.clear()

    def _mark_task_done(self, gen_id: int, emitted: bool = True) -> None:
        with self._lock:
            self._active_count = max(0, self._active_count - 1)
            if not emitted or self._disposed or gen_id != self._generation:
                self._callbacks.pop(gen_id, None)

    def _on_finished(self, gen_id: int, payload: Any) -> None:
        with self._lock:
            cb_pair = self._callbacks.pop(gen_id, None)
            stale = self._disposed or gen_id != self._generation
        if stale or cb_pair is None:
            return
        on_result, _ = cb_pair
        try:
            on_result(payload)
        except RuntimeError as rt_exc:
            if "deleted" not in str(rt_exc).lower():
                raise

    def _on_failed(self, gen_id: int, msg: str) -> None:
        with self._lock:
            cb_pair = self._callbacks.pop(gen_id, None)
            stale = self._disposed or gen_id != self._generation
        if stale or cb_pair is None:
            return
        _, on_error = cb_pair
        if on_error is not None:
            try:
                on_error(msg)
            except RuntimeError as rt_exc:
                if "deleted" not in str(rt_exc).lower():
                    raise
        else:
            logger.debug("Background scan failed (gen=%d): %s", gen_id, msg)

    def submit(
        self,
        fn: Callable[[], Any],
        on_result: Callable[[Any], None],
        on_error: Callable[[str], None] | None = None,
    ) -> int:
        """Submit ``fn`` to ``QThreadPool.globalInstance()`` with a fresh generation id."""
        return self.submit_cancellable(
            lambda _is_cancelled: fn(), on_result=on_result, on_error=on_error, must_finish=True
        )

    def submit_cancellable(
        self,
        fn_with_cancel: Callable[[Callable[[], bool]], Any],
        on_result: Callable[[Any], None],
        on_error: Callable[[str], None] | None = None,
        must_finish: bool = False,
    ) -> int:
        """Submit ``fn_with_cancel(is_cancelled)`` to ``QThreadPool`` with cooperative cancellation.

        ``must_finish`` marks a job that writes files: closing the program waits for it.
        """
        with self._lock:
            if self._disposed:
                return self._generation
            self._generation += 1
            gen_id = self._generation
            self._active_count += 1
            self._callbacks.clear()
            self._callbacks[gen_id] = (on_result, on_error)

        cancel_check = lambda g=gen_id: self.is_stale(g)
        runnable = _ScanRunnable(
            gen_id=gen_id,
            fn=lambda f=fn_with_cancel, cc=cancel_check: f(cc),
            controller=self,
            must_finish=must_finish,
        )
        if must_finish:
            _count_unfinished_job(1)
        QThreadPool.globalInstance().start(runnable)
        return gen_id

    def wait_for_idle(self, timeout_s: float = 5.0) -> bool:
        """Pump Qt events until all submitted tasks and queued deliveries finish."""
        deadline = time.monotonic() + max(0.01, float(timeout_s))
        app = QCoreApplication.instance()
        while time.monotonic() < deadline:
            if app is not None:
                app.processEvents()
            with self._lock:
                done = self._active_count == 0 and not self._callbacks
            if done:
                if app is not None:
                    app.processEvents()
                return True
            time.sleep(0.01)
        if app is not None:
            app.processEvents()
        with self._lock:
            return self._active_count == 0 and not self._callbacks
