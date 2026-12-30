"""Excel automation helpers: a busy Excel is waited for instead of losing the call."""

from __future__ import annotations

import ctypes
import os

import pytest

from src.core import excel_com


@pytest.mark.skipif(os.name != "nt", reason="COM exists on Windows only")
def test_busy_excel_is_retried_until_the_limit() -> None:
    _instance, _vtable, callbacks = excel_com._build_message_filter()
    retry = callbacks[4]
    assert retry(None, None, 0, 2) == excel_com._BUSY_RETRY_MS
    assert retry(None, None, excel_com._BUSY_LIMIT_MS, 2) == ctypes.c_uint32(-1).value
