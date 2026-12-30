"""Shared Excel COM automation session & general value/color helpers.

Consolidates private `DispatchEx("Excel.Application")` lifecycle management,
24-bit BGR color conversion (`AGENTS.md §3`), and safe General value coercion
so `src.core.*` never depends upward on `src.reporting.*`.
"""

from __future__ import annotations

import logging
import math
import os
import re
import threading
from typing import Any

logger = logging.getLogger(__name__)

MSO_AUTOMATION_SECURITY_FORCE_DISABLE = 3
_NUMERIC_STR_RE = re.compile(r"^[+-]?\d+(?:\.\d+)?$")


def rgb_to_excel_bgr(rgb_hex: str) -> int:
    """Convert `#RRGGBB` / `RRGGBB` hex string into Windows Excel COM's 24-bit BGR integer (`0xBBGGRR`)."""
    h = rgb_hex.lstrip("#")
    r, g, b = int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)
    return (b << 16) | (g << 8) | r


def coerce_excel_general_value(val: Any) -> Any:
    """Mimic Excel TextToColumns General conversion without corrupting scientific-like part codes."""
    if val is None:
        return None
    if isinstance(val, bool):
        return val
    if isinstance(val, int):
        return val
    if isinstance(val, float):
        if not math.isfinite(val):
            return None
        return int(val) if val.is_integer() else val
    # Handle pandas/numpy NA scalars without importing pandas
    try:
        if val != val:
            return None
    except Exception:
        pass
    if type(val).__name__ in ("NAType", "NaTType"):
        return None

    s = str(val).strip()
    if not s:
        return None
    if _NUMERIC_STR_RE.match(s):
        digits_only = s.lstrip("+-").replace(".", "")
        if len(digits_only) <= 15:
            try:
                num = float(s)
                if math.isfinite(num):
                    return int(num) if num.is_integer() else num
            except (ValueError, OverflowError):
                return s
    return s


_BUSY_RETRY_MS = 250
_BUSY_LIMIT_MS = 180_000


def _build_message_filter() -> Any:
    """Return a COM IMessageFilter that waits and calls again while Excel is busy.

    Without it Excel answers RPC_E_CALL_REJECTED whenever it is still recalculating, and a pivot refresh
    or a save is lost. pywin32 has no gateway for this interface, hence the small ctypes vtable.
    """
    import ctypes
    from ctypes import wintypes

    ptr, dword = ctypes.c_void_p, wintypes.DWORD
    signatures = (
        ctypes.WINFUNCTYPE(ctypes.c_long, ptr, ptr, ctypes.POINTER(ptr)),  # QueryInterface
        ctypes.WINFUNCTYPE(ctypes.c_ulong, ptr),  # AddRef
        ctypes.WINFUNCTYPE(ctypes.c_ulong, ptr),  # Release
        ctypes.WINFUNCTYPE(dword, ptr, dword, ptr, dword, ptr),  # HandleInComingCall
        ctypes.WINFUNCTYPE(dword, ptr, ptr, dword, dword),  # RetryRejectedCall
        ctypes.WINFUNCTYPE(dword, ptr, ptr, dword, dword),  # MessagePending
    )

    def query_interface(this: int, _iid: int, out: Any) -> int:
        out[0] = this
        return 0

    def retry_rejected_call(_this: int, _task: int, elapsed_ms: int, _reject_type: int) -> int:
        return _BUSY_RETRY_MS if elapsed_ms < _BUSY_LIMIT_MS else 0xFFFFFFFF

    callbacks = (
        signatures[0](query_interface),
        signatures[1](lambda _this: 1),
        signatures[2](lambda _this: 1),
        signatures[3](lambda *_args: 0),  # SERVERCALL_ISHANDLED
        signatures[4](retry_rejected_call),
        signatures[5](lambda *_args: 2),  # PENDINGMSG_WAITDEFPROCESS
    )
    vtable = (ptr * len(callbacks))(*(ctypes.cast(cb, ptr).value for cb in callbacks))
    instance = ptr(ctypes.addressof(vtable))
    return instance, vtable, callbacks


_message_filter: Any = None


def start_private_excel() -> Any:
    """Start a private Excel (DispatchEx: never the user's own window) that is waited for while busy.

    Call it after CoInitialize: COM keeps one message filter per apartment thread.
    """
    global _message_filter
    import win32com.client

    if os.name == "nt":
        try:
            import ctypes

            if _message_filter is None:
                _message_filter = _build_message_filter()
            ctypes.windll.ole32.CoRegisterMessageFilter(ctypes.byref(_message_filter[0]), None)
        except Exception as exc:
            logger.warning("Excel busy-retry filter unavailable: %s", exc)
    return win32com.client.DispatchEx("Excel.Application")


class ExcelComSession:
    """Context manager reusing a single private Excel COM instance across batch workbooks.

    Uses `DispatchEx` so the user's open Excel windows are never touched, disables macros
    via `AutomationSecurity = 3`, and cleans up COM initialization safely on worker threads.
    """

    def __init__(self, use_excel_com: bool | None = None) -> None:
        if use_excel_com is None:
            if "PYTEST_CURRENT_TEST" in os.environ and os.environ.get("SSBOM_FORCE_REAL_EXCEL_COM") != "1":
                use_excel_com = False
            else:
                use_excel_com = os.environ.get("SSBOM_DISABLE_EXCEL_COM") != "1"
        else:
            use_excel_com = bool(use_excel_com) and os.environ.get("SSBOM_DISABLE_EXCEL_COM") != "1"
        self.use_excel_com = use_excel_com
        self.excel: Any = None
        self._co_initialized = False

    def __enter__(self) -> ExcelComSession:
        if not self.use_excel_com:
            return self
        try:
            import pythoncom

            if threading.current_thread() is not threading.main_thread():
                pythoncom.CoInitialize()
                self._co_initialized = True
            else:
                try:
                    pythoncom.CoInitialize()
                    self._co_initialized = True
                except Exception:
                    pass

            excel = start_private_excel()
            excel.Visible = False
            excel.DisplayAlerts = False
            excel.ScreenUpdating = False
            try:
                excel.AutomationSecurity = MSO_AUTOMATION_SECURITY_FORCE_DISABLE
            except Exception:
                pass
            self.excel = excel
        except Exception as exc:
            logger.warning("Excel COM unavailable for ExcelComSession (%s); using headless fallback.", exc)
            self.excel = None
        return self

    def __exit__(self, exc_type: Any, exc_val: Any, exc_tb: Any) -> None:
        if self.excel is not None:
            try:
                self.excel.Quit()
            except Exception as quit_err:
                logger.debug("ExcelComSession Quit error: %s", quit_err)
            self.excel = None
        if self._co_initialized and threading.current_thread() is not threading.main_thread():
            try:
                import pythoncom

                pythoncom.CoUninitialize()
            except Exception as uninit_err:
                logger.debug("ExcelComSession CoUninitialize error: %s", uninit_err)
        self._co_initialized = False
