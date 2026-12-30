"""Shared numeric quantity & part-code normalization utilities.

Centralizes locale-aware number parsing (US/SAP thousands, European comma decimals,
SAP trailing minus, NaN/Inf fail-closed guards) and canonical part-code cleaning
across reconciliation, SAP R3 parsing, PLM tree parsing, CTTT_Total analysis,
inheritance, and master BOM generation.
"""

from __future__ import annotations

import math
import re
from typing import Any

_RE_EU_THOUSANDS_DECIMAL = re.compile(r"^\d{1,3}(\.\d{3})+,\d+$")
_RE_US_THOUSANDS_DECIMAL = re.compile(r"^\d{1,3}(,\d{3})+\.\d+$")
_RE_US_THOUSANDS_INT = re.compile(r"^\d{1,3}(,\d{3})+$")
_RE_EMBEDDED_NUMBER = re.compile(
    r"[-+]?(?:\d{1,3}(?:,\d{3})+(?:\.\d+)?|\d{1,3}(?:\.\d{3})+,\d+|\d+(?:[.,]\d+)?)"
)


def _is_missing_scalar(val: Any) -> bool:
    """Return True if val is None, NaN, Inf, or pandas NA without requiring pandas."""
    if val is None:
        return True
    if isinstance(val, bool):
        return False
    if isinstance(val, float):
        return not math.isfinite(val)
    if isinstance(val, int):
        return False
    # Handle numpy/pandas NA scalars cleanly
    try:
        if val != val:  # NaN check without pandas import overhead
            return True
    except Exception:
        pass
    cls_name = type(val).__name__
    if cls_name in ("NAType", "NaTType"):
        return True
    return False


def parse_quantity(
    val: Any,
    default: float = 0.0,
    *,
    extract_embedded: bool = False,
) -> float:
    """Parse a BOM/SAP/PLM quantity into a finite float safely.

    Handles:
    - None, NaN, +/-Inf, blank strings -> `default`
    - SAP trailing minus (e.g. ``"100-"`` -> ``-100.0``)
    - European thousands + decimal (``"1.250,50"`` -> ``1250.5``)
    - US/SAP thousands + decimal (``"1,250.50"``, ``"1,000.00"`` -> ``1250.5``, ``1000.0``)
    - US/SAP integer thousands (``"1,000"``, ``"1,250,000"`` -> ``1000.0``, ``1250000.0``)
    - Comma-only decimals (``"0,5"``, ``"1,5"``, ``"12,50"`` -> ``0.5``, ``1.5``, ``12.5``)
    - Standard dot decimals (``"1.000"``, ``"2.5"``, ``"100.25"`` -> ``1.0``, ``2.5``, ``100.25``)
    """
    if val is None or isinstance(val, bool):
        return default
    if isinstance(val, (int, float)):
        f_val = float(val)
        return f_val if math.isfinite(f_val) else default
    if _is_missing_scalar(val):
        return default

    s = str(val).strip()
    if not s or s.upper() in ("NAN", "NONE", "NULL", "N/A", "#N/A", "INF", "+INF", "-INF", "INFINITY", "-INFINITY"):
        return default

    is_negative = False
    if s.endswith("-") and len(s) > 1:
        is_negative = True
        s = s[:-1].strip()
    elif s.startswith("-"):
        is_negative = True
        s = s[1:].strip()
    elif s.startswith("+"):
        s = s[1:].strip()

    if not s:
        return default

    normalized = _normalize_numeric_token(s)
    try:
        num = float(normalized)
        if not math.isfinite(num):
            return default
        return -num if is_negative else num
    except ValueError:
        if extract_embedded:
            match = _RE_EMBEDDED_NUMBER.search(s)
            if match:
                try:
                    emb = float(_normalize_numeric_token(match.group(0)))
                    if math.isfinite(emb):
                        return -emb if is_negative else emb
                except ValueError:
                    pass
        return default


def _normalize_numeric_token(s: str) -> str:
    """Convert a stripped numeric string (with optional leading sign) into Python float() syntax."""
    sign = ""
    body = s.strip()
    if body.startswith(("-", "+")):
        sign = body[0]
        body = body[1:].strip()
    if _RE_EU_THOUSANDS_DECIMAL.match(body):
        return sign + body.replace(".", "").replace(",", ".")
    if _RE_US_THOUSANDS_DECIMAL.match(body) or _RE_US_THOUSANDS_INT.match(body):
        return sign + body.replace(",", "")
    if "," in body and "." not in body:
        return sign + body.replace(",", ".")
    return sign + body


def normalize_part_code_str(val: Any) -> str:
    """Normalize a Kyocera part code string cleanly without trailing '.0' or 'NAN' artifacts."""
    if val is None or isinstance(val, bool) or _is_missing_scalar(val):
        return ""
    if isinstance(val, int):
        return str(val)
    if isinstance(val, float):
        if val.is_integer():
            return str(int(val))
        return str(val).strip().upper()
    s = str(val).strip()
    if not s or s.upper() in ("NAN", "NONE", "NAT"):
        return ""
    # Strip accidental float '.0' suffix from Excel/pandas numeric part codes (e.g. "36222250.0")
    if s.endswith(".0") and s[:-2].isdigit():
        s = s[:-2]
    return s.upper()


def clean_scalar_str(val: Any) -> str:
    """Convert a cell/DataFrame scalar into a clean string, mapping None/NaN/NaT to ''."""
    if val is None or _is_missing_scalar(val):
        return ""
    s = str(val).strip()
    if s.lower() in ("nan", "none", "nat"):
        return ""
    return s
