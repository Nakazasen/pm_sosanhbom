"""Read-only Second Source (Substitutes) BOM resolution, download, filtering, and merge for Iris* models.

Design & Safety Guarantees:
1. Zero Impact (0 ms) on non-Iris* models: guarded by is_iris_family_model().
2. Strictly Read-Only on Teamcenter TC2412:
   - Never clicks Import / Import Changes.
   - Never modifies Displayed Columns or clicks 'Save and Export' on KTCT_Trong.
   - Captures Level-2 Substitutes (awb0HasSubstitues) via passive XHR/fetch SOA interception
     and safe tree navigation/scrolling only when Level-2 candidates were not in page 1.
3. Prevents double-counting VN-manufactured units that already start with '3V' (e.g. ISU L 3V2YP58420).
4. Caches downloaded unit BOMs by (mbc_id, revision) in memory and in
   backup_before_second_source_filter/ across batches.
"""

from __future__ import annotations

import copy
import json
import logging
import os
import re
import shutil
import tempfile
import time
import zipfile
from dataclasses import asdict, dataclass
from pathlib import Path
from typing import Any, Callable, Dict, List, Optional, Sequence, Tuple

import openpyxl

from src.automation.tc2412.standardizer import (
    InvalidPLMExportColumnsError,
    inspect_raw_plm_excel_diagnostics,
    is_valid_raw_plm_excel,
    standardize_plm_file,
    write_14_column_workbook,
)
from src.core.models import ModelRule
from src.ui.i18n import t

logger = logging.getLogger(__name__)

# Exact BolocBom unit rules synchronized from ssbom_master.db as offline fallback
OFFLINE_SECOND_SOURCE_UNIT_RULES: Dict[str, List[Dict[str, Optional[str]]]] = {
    "DLPKCAO": [
        {"item_name": "PWB DLP K ASSY", "match_mode": "Full_name", "part_code": "3V2ND01240"},
        {"item_name": "PWB TONNER SENSOR ASSY", "match_mode": "Full_name", "part_code": "3V2XC01100"},
        {"item_name": "CASE DLP LOWER", "match_mode": "Full_name", "part_code": "3V2XC14020"},
        {"item_name": "CASE DLP UPPER", "match_mode": "Full_name", "part_code": "3V2XC14030"},
        {"item_name": "ROLLER MAGNET", "match_mode": "Full_name", "part_code": "302XC14700"},
        {"item_name": "DEVE /D22K-02 VN", "match_mode": "Full_name", "part_code": "3D22KT0V20"},
        {"item_name": "BOTTLE WASTE", "match_mode": "Full_name", "part_code": None},
    ],
    "DLPMCAO": [
        {"item_name": "PWB DLP M ASSY", "match_mode": "Full_name", "part_code": "3V2ND01230"},
        {"item_name": "PWB TONNER SENSOR ASSY", "match_mode": "Full_name", "part_code": "3V2XC01100"},
        {"item_name": "CASE DLP LOWER", "match_mode": "Full_name", "part_code": "3V2XC14020"},
        {"item_name": "CASE DLP UPPER", "match_mode": "Full_name", "part_code": "3V2XC14030"},
        {"item_name": "ROLLER MAGNET", "match_mode": "Full_name", "part_code": "302XC14700"},
        {"item_name": "DEVE /D22M-02 VN", "match_mode": "Full_name", "part_code": "3D22MT0V20"},
        {"item_name": "BOTTLE WASTE", "match_mode": "Full_name", "part_code": None},
    ],
    "DLPCCAO": [
        {"item_name": "PWB DLP C ASSY", "match_mode": "Full_name", "part_code": "3V2ND01220"},
        {"item_name": "PWB TONNER SENSOR ASSY", "match_mode": "Full_name", "part_code": "3V2XC01100"},
        {"item_name": "CASE DLP LOWER", "match_mode": "Full_name", "part_code": "3V2XC14020"},
        {"item_name": "CASE DLP UPPER", "match_mode": "Full_name", "part_code": "3V2XC14030"},
        {"item_name": "ROLLER MAGNET", "match_mode": "Full_name", "part_code": "302XC14700"},
        {"item_name": "DEVE /D22C-02 VN", "match_mode": "Full_name", "part_code": "3D22CT0V20"},
        {"item_name": "BOTTLE WASTE", "match_mode": "Full_name", "part_code": None},
    ],
    "DLPY": [
        {"item_name": "PWB DLP Y ASSY", "match_mode": "Full_name", "part_code": "3V2ND01210"},
        {"item_name": "PWB TONNER SENSOR ASSY", "match_mode": "Full_name", "part_code": "3V2XC01100"},
        {"item_name": "CASE DLP LOWER", "match_mode": "Full_name", "part_code": "3V2XC14020"},
        {"item_name": "CASE DLP UPPER", "match_mode": "Full_name", "part_code": "3V2XC14030"},
        {"item_name": "ROLLER MAGNET", "match_mode": "Full_name", "part_code": "302XC14700"},
        {"item_name": "DEVE /D22Y-02 VN", "match_mode": "Full_name", "part_code": "3D22YT0V20"},
        {"item_name": "BOTTLE WASTE", "match_mode": "Full_name", "part_code": None},
        {"item_name": "PWB DRUM ASSY", "match_mode": "Full_name", "part_code": "3V2XC01080"},
        {"item_name": "PWB ERASER ASSY", "match_mode": "Full_name", "part_code": "3V2XC01090"},
        {"item_name": "P2200 GUIDE LIGHT ERASER PACKING", "match_mode": "Full_name", "part_code": "302XC00640"},
    ],
    "DRUMCAO": [
        {"item_name": "PWB DRUM ASSY", "match_mode": "Full_name", "part_code": "3V2XC01080"},
        {"item_name": "PWB ERASER ASSY", "match_mode": "Full_name", "part_code": "3V2XC01090"},
        {"item_name": "P2200 GUIDE LIGHT ERASER PACKING", "match_mode": "Full_name", "part_code": "302XC00640"},
        {"item_name": "BOTTLE WASTE", "match_mode": "Full_name", "part_code": None},
    ],
    "DRUMYCAO": [
        {"item_name": "PWB DRUM ASSY", "match_mode": "Full_name", "part_code": "3V2XC01080"},
        {"item_name": "PWB ERASER ASSY", "match_mode": "Full_name", "part_code": "3V2XC01090"},
        {"item_name": "P2200 GUIDE LIGHT ERASER PACKING", "match_mode": "Full_name", "part_code": "302XC00640"},
        {"item_name": "BOTTLE WASTE", "match_mode": "Full_name", "part_code": None},
    ],
    "LSUCAO": [
        {"item_name": "PWB PD ASSY", "match_mode": "Full_name", "part_code": "3V2P301190"},
        {"item_name": "PWB APC ASSY", "match_mode": "Full_name", "part_code": "3V2ND01200"},
        {"item_name": "PWB THERMISTOR ASSY", "match_mode": "Full_name", "part_code": "3V2RV01130"},
        {"item_name": "PWB MOTOR ASSY", "match_mode": "Full_name", "part_code": "3V2RV01151"},
        {"item_name": "FRAME LSU", "match_mode": "Full_name", "part_code": "3V2V819010"},
        {"item_name": "P2200 MOUNT LD BLOCK PACKING", "match_mode": "Full_name", "part_code": "302ND00620"},
        {"item_name": "BOTTLE WASTE", "match_mode": "Full_name", "part_code": None},
    ],
    "LSUTHAP": [
        {"item_name": "PWB PD ASSY", "match_mode": "Full_name", "part_code": "3V2P301190"},
        {"item_name": "PWB APC ASSY", "match_mode": "Full_name", "part_code": "3V2XD01250"},
        {"item_name": "PWB THERMISTOR ASSY", "match_mode": "Full_name", "part_code": "3V2RV01130"},
        {"item_name": "PWB MOTOR ASSY", "match_mode": "Full_name", "part_code": "3V2RV01151"},
        {"item_name": "FRAME LSU", "match_mode": "Full_name", "part_code": "3V2V819010"},
        {"item_name": "P2200 MOUNT LD BLOCK PACKING", "match_mode": "Full_name", "part_code": "302ND00620"},
        {"item_name": "BOTTLE WASTE", "match_mode": "Full_name", "part_code": None},
    ],
    "LSU MONO": [
        {"item_name": "BOTTLE WASTE", "match_mode": "Full_name", "part_code": None},
    ],
}

_PASSIVE_SUBSTITUTE_SNIFFER_JS = r"""
(function(resetData) {
    function ingestSoaText(txt) {
        if (!txt || txt.indexOf("ServiceData") === -1) return;
        try {
            var data = JSON.parse(txt);
            ingestSoaJson(data);
        } catch (e) {}
    }

    function ingestSoaJson(data) {
        if (!data || !data.ServiceData || !data.ServiceData.modelObjects) return;
        var objs = data.ServiceData.modelObjects;
        var seen = window.__ssbomSeenThids || {};
        var subMap = window.__ssbomSubMap || {};
        for (var uid in objs) {
            if (!Object.prototype.hasOwnProperty.call(objs, uid)) continue;
            var m = uid.match(/Thid_(.+?)(?:\.\.|,,|$)/);
            if (!m) continue;
            var key = m[1];
            var props = objs[uid] && objs[uid].props;
            if (!props) continue;
            var subProp = props.awb0HasSubstitues || props.awb0HasSubstitutes;
            if (!subProp) continue;
            seen[key] = 1;
            var dbv = subProp.dbValues || [];
            var uiv = subProp.uiValues || [];
            var cleaned = [];
            for (var i = 0; i < uiv.length; i++) {
                var val = String(uiv[i] == null ? "" : uiv[i]).trim();
                if (val) cleaned.push(val);
            }
            if ((dbv.length > 0 && String(dbv[0]) === "1") || cleaned.length > 0) {
                if (cleaned.length > 0) {
                    var existing = subMap[key] || [];
                    for (var j = 0; j < cleaned.length; j++) {
                        if (existing.indexOf(cleaned[j]) === -1) existing.push(cleaned[j]);
                    }
                    subMap[key] = existing;
                }
            }
        }
        window.__ssbomSeenThids = seen;
        window.__ssbomSubMap = subMap;
    }

    if (resetData || !window.__ssbomSubMap) {
        window.__ssbomSubMap = {};
        window.__ssbomSeenThids = {};
    }

    if (window.__ssbomSubHookInstalled) {
        return true;
    }
    window.__ssbomSubHookInstalled = true;

    if (window.fetch) {
        var origFetch = window.fetch;
        window.fetch = function() {
            return origFetch.apply(this, arguments).then(function(resp) {
                try {
                    resp.clone().text().then(ingestSoaText).catch(function(){});
                } catch (e) {}
                return resp;
            });
        };
    }

    var origOpen = XMLHttpRequest.prototype.open;
    var origSend = XMLHttpRequest.prototype.send;
    XMLHttpRequest.prototype.open = function(method, url) {
        this.__ssbomUrl = url ? String(url) : "";
        return origOpen.apply(this, arguments);
    };
    XMLHttpRequest.prototype.send = function() {
        var self = this;
        if (!self.__ssbomLoadBound) {
            self.__ssbomLoadBound = true;
            self.addEventListener("load", function() {
                try {
                    ingestSoaText(self.responseText || "");
                } catch (e) {}
            });
        }
        return origSend.apply(this, arguments);
    };
    return true;
})(arguments[0]);
"""

_READ_SUBSTITUTE_SNIFFER_JS = r"""
return {
    installed: Boolean(window.__ssbomSubHookInstalled),
    subMap: window.__ssbomSubMap || {},
    seenThids: window.__ssbomSeenThids || {}
};
"""


@dataclass
class SecondSourceCandidate:
    """Level-2 sub-assembly row in raw KTCT_Trong BOM eligible for Second Source resolution."""

    parent_row_idx: int
    parent_part: str
    parent_name: str
    parent_qty: float
    tcuid: str
    thid_tail: str


@dataclass
class ResolvedSecondSourceUnit:
    """Validated Vietnam 3V... Second Source assembly attached to a Level-2 parent row."""

    parent_part: str
    parent_name: str
    parent_qty: float
    mbc_id: str
    revision: str
    sub_part_code: str
    sub_item_name: str
    boloc_model: Optional[str]


@dataclass
class PreparedSecondSourceBOM:
    """Downloaded and BolocBom-filtered Second Source unit BOM ready for standalone save + merge."""

    unit: ResolvedSecondSourceUnit
    standalone_rows_14: List[List[Any]]
    raw_backup_path: Path


def is_iris_family_model(model_name: Optional[str]) -> bool:
    """Return True strictly for Iris* machine models (0 ms gate isolating all other models)."""
    if not model_name or not isinstance(model_name, str):
        return False
    cleaned = re.sub(r"[^a-z0-9]", "", model_name.strip().lower())
    return cleaned.startswith("iris")


def resolve_second_source_bolocbom_model(
    sub_item_name: str,
    parent_item_name: str = "",
) -> Optional[str]:
    """Map a Vietnam 3V... Second Source assembly name to its BolocBom unit model key."""
    combined = f"{sub_item_name or ''} {parent_item_name or ''}".upper()
    sub_up = (sub_item_name or "").upper()

    if "DLP" in combined:
        if re.search(r"(?:\(\s*K\s*\)|(?<![A-Z0-9])K(?![A-Z0-9]))", sub_up) or re.search(r"(?:\(\s*K\s*\)|(?<![A-Z0-9])K(?![A-Z0-9]))", combined):
            return "DLPKCAO"
        if re.search(r"(?:\(\s*M\s*\)|(?<![A-Z0-9])M(?![A-Z0-9]))", sub_up) or re.search(r"(?:\(\s*M\s*\)|(?<![A-Z0-9])M(?![A-Z0-9]))", combined):
            return "DLPMCAO"
        if re.search(r"(?:\(\s*C\s*\)|(?<![A-Z0-9])C(?![A-Z0-9]))", sub_up) or re.search(r"(?:\(\s*C\s*\)|(?<![A-Z0-9])C(?![A-Z0-9]))", combined):
            return "DLPCCAO"
        if re.search(r"(?:\(\s*Y\s*\)|(?<![A-Z0-9])Y(?![A-Z0-9]))", sub_up) or re.search(r"(?:\(\s*Y\s*\)|(?<![A-Z0-9])Y(?![A-Z0-9]))", combined):
            return "DLPY"

    if "LSU" in combined:
        if "MONO" in combined:
            return "LSU MONO"
        if "2BEAM" in combined:
            return "LSUTHAP"
        if "4BEAM" in combined:
            return "LSUCAO"

    if "DRUM" in combined:
        if ") Y" in combined or " Y UNIT" in combined or " Y PACKING" in combined:
            return "DRUMYCAO"
        return "DRUMCAO"

    return None


def _parse_level_int(raw_val: Any) -> int:
    from src.core.tc24_roundtrip import parse_tc24_level_int

    parsed = parse_tc24_level_int(raw_val)
    return parsed if parsed is not None else 0


def _parse_qty_float(raw_val: Any, default: float = 1.0) -> float:
    if raw_val is None or str(raw_val).strip() == "":
        return default
    try:
        return float(str(raw_val).strip())
    except Exception:
        return default


def _find_header_col(headers: Sequence[Any], candidates: Sequence[str], default: Optional[int] = None) -> Optional[int]:
    from src.core.tc24_roundtrip import find_header_index_by_priority

    return find_header_index_by_priority(headers, candidates, default_idx=default)


def extract_level2_subassembly_candidates(raw_excel_path: Path) -> List[SecondSourceCandidate]:
    """Scan a raw TC24 KTCT_Trong Excel export for non-3V Level-2 sub-assemblies.

    Excludes ACCESSORIES, ELEC UNIT, leaf parts (no children), and Level-2 items
    whose part code already starts with '3V' (e.g. ISU L 3V2YP58420) to prevent
    double-counting.
    """
    p = Path(raw_excel_path)
    if not p.is_file():
        return []

    wb = openpyxl.load_workbook(str(p), read_only=True, data_only=True)
    try:
        ws = wb.active or (wb.worksheets[0] if wb.worksheets else None)
        if ws is None:
            return []
        if hasattr(ws, "reset_dimensions"):
            ws.reset_dimensions()
        raw_rows = [list(r) for r in ws.iter_rows(values_only=True)]
    finally:
        wb.close()

    if len(raw_rows) < 3:
        return []

    from src.core.tc24_roundtrip import filter_tc24_removed_rows, resolve_tc24_level_col

    raw_rows, cm0_res = filter_tc24_removed_rows(p, raw_rows)
    if cm0_res.removed_excel_rows:
        logger.info(
            "Filtered %d Cm0RemovedLine rows before Level-2 candidate scan in %s (mode=%s)",
            len(cm0_res.removed_excel_rows),
            p.name,
            cm0_res.match_mode,
        )
    if len(raw_rows) < 3:
        return []

    headers = raw_rows[0]
    norm_headers = [str(c).strip().lower() for c in headers if c is not None]
    is_27_col = len(headers) >= 25 and ("revision name" in norm_headers or "assembly indicator" in norm_headers)

    lvl_col = resolve_tc24_level_col(
        headers,
        raw_rows[1:],
        is_27_col=is_27_col,
        default_idx=0 if is_27_col else 1,
    )
    pid_col = _find_header_col(headers, ("item id", "part number", "parts no", "revision name", "name", "id"), 3)
    if pid_col is None:
        pid_col = 3
    qty_col = _find_header_col(headers, ("quantity", "qty"), 7 if is_27_col else 5)
    if qty_col is None:
        qty_col = 7 if is_27_col else 5
    name_col = _find_header_col(headers, ("parts text", "item name", "description", "object name"), 4 if is_27_col else 7)
    if name_col is None:
        name_col = 4 if is_27_col else 7
    tcuid_col = _find_header_col(headers, ("tcuid",), 23 if len(headers) > 23 else None)

    candidates: List[SecondSourceCandidate] = []
    in_elec = False
    in_accessories = False

    for idx in range(2, len(raw_rows)):
        row = raw_rows[idx]
        lvl = _parse_level_int(row[lvl_col] if len(row) > lvl_col else 0)
        pid = str(row[pid_col] if len(row) > pid_col and row[pid_col] is not None else "").strip().upper()
        pname = str(row[name_col] if len(row) > name_col and row[name_col] is not None else "").strip()

        if lvl <= 1:
            in_elec = False
            in_accessories = "accessories" in pname.lower()
            continue

        if in_accessories:
            continue

        if lvl == 2:
            if "elec unit" in pname.lower() or ("3vc" in pid.lower() and "58500" in pid.lower()):
                in_elec = True
                continue
            in_elec = False
        elif in_elec:
            continue

        if lvl != 2 or not pid:
            continue

        # Never resolve second source for assemblies already starting with '3V'
        if pid.startswith("3V"):
            continue

        next_lvl = _parse_level_int(
            raw_rows[idx + 1][lvl_col]
            if idx + 1 < len(raw_rows) and len(raw_rows[idx + 1]) > lvl_col
            else 0
        )
        if next_lvl <= 2:
            continue

        parent_qty = _parse_qty_float(row[qty_col] if len(row) > qty_col else None, default=1.0)
        tcuid = (
            str(row[tcuid_col] if tcuid_col is not None and len(row) > tcuid_col and row[tcuid_col] is not None else "").strip()
        )
        parts = [seg for seg in tcuid.split(":") if seg]
        thid_tail = "/".join(parts[1:]) if len(parts) >= 2 else ""

        candidates.append(
            SecondSourceCandidate(
                parent_row_idx=idx,
                parent_part=pid,
                parent_name=pname,
                parent_qty=parent_qty,
                tcuid=tcuid,
                thid_tail=thid_tail,
            )
        )

    return candidates


def parse_substitute_ui_values(
    ui_values: Sequence[str],
    candidate: SecondSourceCandidate,
) -> List[ResolvedSecondSourceUnit]:
    """Parse Teamcenter awb0HasSubstitues uiValues into eligible 3V... Second Source units."""
    resolved: List[ResolvedSecondSourceUnit] = []
    seen_keys: set[Tuple[str, str, str]] = set()

    for raw_entry in ui_values or ():
        if not raw_entry:
            continue
        for token in str(raw_entry).split(",#NL#"):
            entry = token.strip()
            if not entry:
                continue
            segments = [seg.strip() for seg in entry.split(";")]
            if len(segments) < 2:
                continue

            mbc_and_rev = segments[0]
            if "/" in mbc_and_rev:
                mbc_id, rev = mbc_and_rev.split("/", 1)
            else:
                mbc_id, rev = mbc_and_rev, ""
            mbc_id = mbc_id.strip()
            rev = rev.strip()

            raw_sub_part = segments[1]
            sub_part_code = re.sub(r"^\d+-", "", raw_sub_part).strip().upper()
            sub_item_name = segments[2].strip() if len(segments) >= 3 else ""

            if not mbc_id or not sub_part_code.startswith("3V"):
                continue

            name_up = sub_item_name.upper()
            if any(skip in name_up for skip in ("PWB ", "P.W.BOARD", "ELEC UNIT")):
                continue

            boloc_model = resolve_second_source_bolocbom_model(sub_item_name, candidate.parent_name)
            if "UNIT" not in name_up and "ASSY" not in name_up and boloc_model is None:
                continue

            dedup_key = (candidate.parent_part, mbc_id.upper(), rev.upper())
            if dedup_key in seen_keys:
                continue
            seen_keys.add(dedup_key)

            resolved.append(
                ResolvedSecondSourceUnit(
                    parent_part=candidate.parent_part,
                    parent_name=candidate.parent_name,
                    parent_qty=candidate.parent_qty,
                    mbc_id=mbc_id,
                    revision=rev,
                    sub_part_code=sub_part_code,
                    sub_item_name=sub_item_name,
                    boloc_model=boloc_model,
                )
            )

    return resolved


def install_or_reset_substitute_sniffer(driver: Any, reset: bool = True) -> bool:
    """Install passive read-only SOA listener for awb0HasSubstitues on fetch and XHR."""
    try:
        return bool(driver.execute_script(_PASSIVE_SUBSTITUTE_SNIFFER_JS, bool(reset)))
    except Exception as exc:
        logger.debug("Passive substitute sniffer injection skipped: %s", exc)
        return False


def get_captured_substitute_map(driver: Any) -> Tuple[Dict[str, List[str]], Dict[str, int]]:
    """Return (sub_map, seen_thids) currently captured by the passive SOA sniffer."""
    try:
        res = driver.execute_script(_READ_SUBSTITUTE_SNIFFER_JS)
        if isinstance(res, dict):
            return dict(res.get("subMap") or {}), dict(res.get("seenThids") or {})
    except Exception as exc:
        logger.debug("Reading captured substitute map failed: %s", exc)
    return {}, {}


def _close_right_command_panel(driver: Any) -> None:
    from selenium.webdriver.common.by import By

    try:
        close_btns = driver.find_elements(
            By.CSS_SELECTOR,
            "button[command-id='Awp0ClosePanel'], button.aw-commands-close, button[aria-label='Close'], button[title='Close']",
        )
        for cb in close_btns:
            if cb.is_displayed():
                driver.execute_script("arguments[0].click();", cb)
                time.sleep(0.3)
    except Exception:
        pass


def _scroll_all_table_viewports(
    driver: Any,
    fractions: Sequence[float] = (0.0, 0.35, 0.7, 1.0),
    pause_sec: float = 1.0,
) -> None:
    """Scroll wide Active Workspace table viewports to trigger lazy SOA property loads."""
    try:
        for frac in fractions:
            driver.execute_script(
                """
                var frac = arguments[0];
                document.querySelectorAll('.aw-splm-tableViewport, .ui-grid-viewport, div').forEach(function(el) {
                    if (el.scrollHeight > el.clientHeight + 100 && el.getBoundingClientRect().width > 250) {
                        el.scrollTop = Math.floor(el.scrollHeight * frac);
                    }
                });
                """,
                float(frac),
            )
            if pause_sec > 0:
                time.sleep(pause_sec)
    except Exception as exc:
        logger.debug("Wide-viewport scroll stopped early: %s", exc)


def _try_expand_to_level_2(driver: Any) -> bool:
    """Expand/collapse tree to Level 2 via inline expansionLevel input inside Awb0Expand popup."""
    from selenium.webdriver.common.by import By
    from selenium.webdriver.common.keys import Keys

    try:
        exp_btns = driver.find_elements(
            By.CSS_SELECTOR,
            "button[button-id='Awb0Expand'], button.aw-commandId-Awb0Expand, button[command-id='Awb0Expand']",
        )
        exp_btn = next((b for b in exp_btns if b.is_displayed()), None)
        if not exp_btn:
            return False

        try:
            exp_btn.click()
        except Exception:
            driver.execute_script("arguments[0].click();", exp_btn)
        time.sleep(1.2)

        lvl_inputs = [
            e
            for e in driver.find_elements(
                By.CSS_SELECTOR,
                "div.aw-popup input, div.sw-popup input, input[name='expansionLevel'], input[placeholder='n']",
            )
            if e.is_displayed() and e.is_enabled()
        ]
        if lvl_inputs:
            inp = lvl_inputs[0]
            inp.click()
            inp.send_keys(Keys.CONTROL + "a")
            inp.send_keys("2")
            inp.send_keys(Keys.ENTER)
            time.sleep(4.5)
            return True

        # Legacy fallback in case a command panel was opened instead of inline popup
        menu_items = driver.find_elements(
            By.CSS_SELECTOR,
            "div.aw-widgets-cellListItem, [command-id*='Expand'], div.sw-popup li, div.aw-popup li",
        )
        for item in menu_items:
            try:
                txt = (item.text or "").strip().lower()
                cid = (item.get_attribute("command-id") or "").lower()
                if "expand to level" in txt or "awb0expandtolevel" in cid:
                    driver.execute_script("arguments[0].click();", item)
                    time.sleep(1.0)
                    for inp2 in driver.find_elements(
                        By.CSS_SELECTOR,
                        "div.aw-popup input, div.sw-popup input, input[name='expansionLevel'], input[placeholder='n']",
                    ):
                        if inp2.is_displayed() and inp2.is_enabled():
                            inp2.click()
                            inp2.send_keys(Keys.CONTROL + "a")
                            inp2.send_keys("2")
                            inp2.send_keys(Keys.ENTER)
                            time.sleep(4.5)
                            return True
            except Exception:
                continue
        return False
    except Exception as exc:
        logger.debug("Expand to Level 2 helper could not complete: %s", exc)
        return False


def pre_capture_level2_substitutes_before_full_expand(driver: Any) -> None:
    """Capture Level-2 Substitutes (~121 rows) via Expand to Level 2 BEFORE full 7-level Expand Below."""
    install_or_reset_substitute_sniffer(driver, reset=False)
    _close_right_command_panel(driver)
    if _try_expand_to_level_2(driver):
        _scroll_all_table_viewports(driver, fractions=(0.0, 0.35, 0.7, 1.0), pause_sec=1.0)
        # Always scroll back to top so Active Workspace remounts root row (data-indexnumber='0').
        _scroll_all_table_viewports(driver, fractions=(0.0,), pause_sec=0.5)


def ensure_all_level2_substitutes_captured(
    driver: Any,
    wait: Any,
    candidates: Sequence[SecondSourceCandidate],
    log_fn: Optional[Callable[[str], None]] = None,
) -> Dict[str, List[str]]:
    """Ensure every Level-2 candidate's thid_tail has been observed in SOA awb0HasSubstitues responses."""
    _ = wait
    sub_map, seen_thids = get_captured_substitute_map(driver)
    tracked = [c for c in candidates if c.thid_tail]
    if not tracked:
        return sub_map

    missing = [c for c in tracked if c.thid_tail not in seen_thids]
    if not missing:
        return sub_map

    if log_fn:
        log_fn(t("plm_download.worker_log_2nd_fetching", count=len(missing)))

    install_or_reset_substitute_sniffer(driver, reset=False)
    _close_right_command_panel(driver)

    if _try_expand_to_level_2(driver):
        _scroll_all_table_viewports(driver, fractions=(0.0, 0.35, 0.7, 1.0), pause_sec=1.0)
        _scroll_all_table_viewports(driver, fractions=(0.0,), pause_sec=0.4)
        sub_map, seen_thids = get_captured_substitute_map(driver)
        missing = [c for c in tracked if c.thid_tail not in seen_thids]

    if not missing:
        return sub_map

    _scroll_all_table_viewports(driver, fractions=(0.0, 0.2, 0.4, 0.6, 0.8, 1.0), pause_sec=1.0)
    _scroll_all_table_viewports(driver, fractions=(0.0,), pause_sec=0.4)
    sub_map, _ = get_captured_substitute_map(driver)
    return sub_map


def resolve_units_from_sub_map(
    candidates: Sequence[SecondSourceCandidate],
    sub_map: Dict[str, List[str]],
) -> List[ResolvedSecondSourceUnit]:
    """Match Level-2 sub-assembly candidates against captured awb0HasSubstitues map."""
    normalized_sub_map: Dict[str, List[str]] = {}
    for raw_key, raw_vals in sub_map.items():
        clean_key = str(raw_key).split("..", 1)[0].split(",,", 1)[0]
        if clean_key and raw_vals:
            bucket = normalized_sub_map.setdefault(clean_key, [])
            for val in raw_vals:
                if val not in bucket:
                    bucket.append(val)

    units: List[ResolvedSecondSourceUnit] = []
    seen_pairs: set[Tuple[str, str]] = set()
    for cand in candidates:
        ui_vals = normalized_sub_map.get(cand.thid_tail)
        if not ui_vals and cand.tcuid:
            parts = [seg for seg in cand.tcuid.split(":") if seg]
            if parts:
                last_seg = parts[-1]
                for key, vals in normalized_sub_map.items():
                    if key.endswith(last_seg):
                        ui_vals = vals
                        break
        if ui_vals:
            for unit in parse_substitute_ui_values(ui_vals, cand):
                pair = (unit.parent_part.strip().upper(), unit.sub_part_code.strip().upper())
                if pair not in seen_pairs:
                    seen_pairs.add(pair)
                    units.append(unit)
    return units


def save_second_source_manifest(
    manifest_path: Path,
    units: Sequence[ResolvedSecondSourceUnit],
    *,
    complete: bool = True,
) -> Path:
    """Persist resolved Level-2 Second Source unit list next to cached raw BOM backup."""
    manifest_path.parent.mkdir(parents=True, exist_ok=True)
    payload = {
        "schema": 2,
        "complete": bool(complete),
        "units": [asdict(u) for u in units],
    }
    tmp = manifest_path.with_suffix(".tmp")
    tmp.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
    tmp.replace(manifest_path)
    return manifest_path


def load_second_source_manifest(
    manifest_path: Path,
) -> Optional[List[ResolvedSecondSourceUnit]]:
    """Load persisted Second Source unit manifest only when schema == 2 and complete is True."""
    if not manifest_path.is_file():
        return None
    try:
        data = json.loads(manifest_path.read_text(encoding="utf-8"))
        if not isinstance(data, dict) or data.get("schema") != 2 or data.get("complete") is not True:
            return None
        raw_units = data.get("units")
        if not isinstance(raw_units, list):
            return None
        return [
            ResolvedSecondSourceUnit(
                parent_part=str(u["parent_part"]),
                parent_name=str(u.get("parent_name", "")),
                parent_qty=float(u.get("parent_qty", 1.0)),
                mbc_id=str(u["mbc_id"]),
                revision=str(u.get("revision", "")),
                sub_part_code=str(u["sub_part_code"]),
                sub_item_name=str(u.get("sub_item_name", "")),
                boloc_model=u.get("boloc_model"),
            )
            for u in raw_units
            if isinstance(u, dict) and u.get("mbc_id") and u.get("sub_part_code")
        ]
    except Exception as exc:
        logger.debug("Could not read second source manifest %s: %s", manifest_path, exc)
        return None


def _open_content_tab_and_expand(
    driver: Any,
    wait: Any,
    expand_wait_sec: float = 10.0,
    expected_part_codes: Optional[Sequence[str]] = None,
) -> None:
    from selenium.common.exceptions import StaleElementReferenceException
    from selenium.webdriver.common.by import By
    from selenium.webdriver.support import expected_conditions as EC

    content_tab_found = False
    for _attempt in range(10):
        tabs = driver.find_elements(
            By.XPATH,
            "//a[normalize-space()='Content' or @title='Content' or @data-locator='tab-tc_xrt_Content']"
            " | //span[normalize-space()='Content' or @title='Content']"
            " | //li[contains(@class,'sw-tab')]//a[normalize-space()='Content']",
        )
        for tab_el in tabs:
            try:
                if tab_el.is_displayed():
                    try:
                        tab_el.click()
                    except Exception:
                        driver.execute_script("arguments[0].click();", tab_el)
                    content_tab_found = True
                    break
            except Exception:
                pass
        if content_tab_found:
            time.sleep(2.5)
            exp_test = driver.find_elements(
                By.CSS_SELECTOR,
                "button[button-id='Awb0Expand'], button.aw-commandId-Awb0Expand, button[command-id='Awb0Expand']",
            )
            if exp_test and any(b.is_displayed() for b in exp_test):
                break
        time.sleep(1.0)

    from .client import click_tc24_expand_below

    expanded = click_tc24_expand_below(
        driver,
        wait,
        expand_wait_sec=expand_wait_sec,
        max_attempts=3,
        expected_part_codes=expected_part_codes,
    )
    if not expanded:
        logger.warning("Second-source BOM expansion (Awb0ExpandBelow) was skipped after retries.")


def capture_level2_substitutes_on_open_item(
    tc_client: Any,
    part_code: str,
    candidates: Sequence[SecondSourceCandidate],
    log_fn: Optional[Callable[[str], None]] = None,
) -> Dict[str, List[str]]:
    """Open an already-cached machine's Content tab briefly (no re-export) to capture Level-2 Substitutes."""
    from selenium.common.exceptions import NoSuchElementException, StaleElementReferenceException
    from selenium.webdriver.support.ui import WebDriverWait

    driver = tc_client.driver
    wait = WebDriverWait(
        driver, 25, ignored_exceptions=(NoSuchElementException, StaleElementReferenceException)
    )
    _close_right_command_panel(driver)
    tc_client.search_item(part_code, timeout=45)
    time.sleep(2.0)
    install_or_reset_substitute_sniffer(driver, reset=True)

    # Open Content tab without full 7-level Expand Below; Level-2 expand covers all candidates quickly
    from selenium.webdriver.common.by import By

    for _attempt in range(8):
        tabs = driver.find_elements(
            By.XPATH,
            "//a[normalize-space()='Content' or @title='Content' or @data-locator='tab-tc_xrt_Content']"
            " | //span[normalize-space()='Content' or @title='Content']"
            " | //li[contains(@class,'sw-tab')]//a[normalize-space()='Content']",
        )
        clicked = False
        for tab_el in tabs:
            try:
                if tab_el.is_displayed():
                    driver.execute_script("arguments[0].click();", tab_el)
                    clicked = True
                    break
            except Exception:
                pass
        if clicked:
            time.sleep(3.0)
            if driver.find_elements(
                By.CSS_SELECTOR,
                "button[button-id='Awb0Expand'], button.aw-commandId-Awb0Expand, button[command-id='Awb0Expand']",
            ):
                break
        time.sleep(1.0)

    return ensure_all_level2_substitutes_captured(driver, wait, candidates, log_fn=log_fn)


def download_unit_raw_from_tc(
    tc_client: Any,
    unit: ResolvedSecondSourceUnit,
    download_scratch: Path,
    raw_backup_dest: Path,
    ensure_ktct_fn: Callable[[Any, Any, Any], bool],
    safe_export_trigger_fn: Callable[..., bool],
    is_macro_fn: Callable[[Path], bool],
    convert_pure_xlsx_fn: Callable[[Path, Path], bool],
) -> Path:
    """Download a single Second Source (MBC_xxx / rev) raw KTCT_Trong BOM from TC2412 safely."""
    from selenium.common.exceptions import NoSuchElementException, StaleElementReferenceException
    from selenium.webdriver.common.by import By
    from selenium.webdriver.support import expected_conditions as EC
    from selenium.webdriver.support.ui import WebDriverWait

    driver = tc_client.driver
    wait = WebDriverWait(
        driver, 25, ignored_exceptions=(NoSuchElementException, StaleElementReferenceException)
    )
    unit_scratch = download_scratch / f"sub_{unit.sub_part_code}_{int(time.time() * 1000)}"
    unit_scratch.mkdir(parents=True, exist_ok=True)

    try:
        for cdp_cmd in ("Browser.setDownloadBehavior", "Page.setDownloadBehavior"):
            try:
                driver.execute_cdp_cmd(
                    cdp_cmd,
                    {"behavior": "allow", "downloadPath": str(unit_scratch.resolve())},
                )
                break
            except Exception:
                continue

        _close_right_command_panel(driver)
        tc_client.search_item(unit.mbc_id, part_rev=unit.revision or None, timeout=45)
        time.sleep(2.0)

        expected_codes = tuple(c for c in (unit.sub_part_code, unit.mbc_id) if c)
        _open_content_tab_and_expand(
            driver,
            wait,
            expand_wait_sec=8.0,
            expected_part_codes=expected_codes or None,
        )

        exp_imp_btn = wait.until(
            EC.element_to_be_clickable(
                (
                    By.CSS_SELECTOR,
                    "button[command-id='Arm0ExportImport'], button[button-id='Arm0ExportImport'], button.aw-commandId-Arm0ExportImport",
                )
            )
        )
        try:
            exp_imp_btn.click()
        except Exception:
            driver.execute_script("arguments[0].click();", exp_imp_btn)
        time.sleep(1.5)

        popup_items = wait.until(
            lambda d: d.find_elements(
                By.CSS_SELECTOR, "div.aw-popup-commandListContainer, div.aw-popup, div.sw-popup"
            )
        )
        target_btn = None
        for popup in popup_items:
            if popup.is_displayed():
                for it in popup.find_elements(By.CSS_SELECTOR, ".aw-command, .aw-widgets-cellListItem, button, a"):
                    try:
                        txt = (it.text or "").strip().lower()
                        cid = (it.get_attribute("command-id") or "").lower()
                        if "import" in txt or "import" in cid:
                            continue
                        if ("export" in txt and "excel" in txt) or cid == "awp0exporttoexcel":
                            target_btn = it
                            break
                    except StaleElementReferenceException:
                        pass
            if target_btn:
                break

        if target_btn is not None:
            try:
                target_btn.click()
            except Exception:
                driver.execute_script("arguments[0].click();", target_btn)
        else:
            safe_export_trigger_fn(driver, timeout=10)
        time.sleep(2.5)

        panel = None
        has_ktct = False
        for _try in range(3):
            panel = wait.until(
                EC.presence_of_element_located(
                    (By.CSS_SELECTOR, "form.sw-command-panel, div.sw-right-dialog form, form")
                )
            )
            has_ktct = ensure_ktct_fn(driver, panel, wait)
            if has_ktct:
                break
            time.sleep(1.5)

        if not has_ktct or panel is None:
            raise InvalidPLMExportColumnsError(
                f"Cannot select KTCT_Trong preset for Second Source {unit.mbc_id} ({unit.sub_part_code})"
            )

        # Uncheck Background export if checked
        for cb in panel.find_elements(By.CSS_SELECTOR, "input[type='checkbox']"):
            try:
                parent_lbl = cb.find_element(
                    By.XPATH, "./ancestor::label | ./ancestor::div[contains(@class,'checkbox')]"
                )
                if "background" in parent_lbl.text.lower():
                    is_checked = (
                        cb.is_selected()
                        or cb.get_attribute("aria-checked") == "true"
                        or "checked" in (cb.get_attribute("class") or "")
                    )
                    if is_checked:
                        driver.execute_script("arguments[0].click();", cb)
                        time.sleep(0.4)
            except Exception:
                pass

        # CRITICAL SAFETY GUARD: Never click 'Save and Export' (overwrites shared KTCT_Trong preset)
        export_btn = wait.until(
            EC.element_to_be_clickable(
                (By.XPATH, "//button[normalize-space()='Export' or @button-id='exportBtn']")
            )
        )
        btn_txt = (export_btn.text or "").strip().lower()
        btn_cls = (export_btn.get_attribute("class") or "").lower()
        if "save" in btn_txt or "update_or_create_new_arrangement" in btn_cls:
            raise RuntimeError(
                "Refusing to click 'Save and Export' to protect shared Teamcenter KTCT_Trong arrangement."
            )

        export_click_ts = time.time()
        driver.execute_script("arguments[0].click();", export_btn)

        start_dl_wait = time.time()
        downloaded_path = None
        last_size = -1
        stable_count = 0
        while time.time() - start_dl_wait < 60:
            time.sleep(1.0)
            cr_files = (
                list(unit_scratch.glob("*.crdownload"))
                + list(unit_scratch.glob("*.tmp"))
                + list(unit_scratch.glob("*.download"))
                + list(download_scratch.glob("*.crdownload"))
                + list(download_scratch.glob("*.tmp"))
                + list(download_scratch.glob("*.download"))
            )
            if cr_files:
                continue

            cand_files = [
                f
                for f in unit_scratch.glob("*")
                if f.is_file() and not f.name.endswith((".crdownload", ".tmp", ".download", ".pure.xlsx"))
            ]
            if not cand_files:
                for f in download_scratch.iterdir():
                    if (
                        f.is_file()
                        and not f.name.endswith((".crdownload", ".tmp", ".download", ".pure.xlsx"))
                        and f.stat().st_mtime >= export_click_ts - 1.5
                    ):
                        moved_cand = unit_scratch / f.name
                        try:
                            shutil.move(str(f), str(moved_cand))
                            cand_files.append(moved_cand)
                        except Exception as mv_exc:
                            logger.debug("Deferred move of Second Source download %s: %s", f.name, mv_exc)
            if cand_files:
                cand = cand_files[0]
                curr_size = cand.stat().st_size
                if curr_size > 800:
                    if curr_size == last_size:
                        stable_count += 1
                    else:
                        stable_count = 0
                        last_size = curr_size
                    if stable_count >= 1 and zipfile.is_zipfile(cand):
                        downloaded_path = cand
                        break

        if not downloaded_path:
            raise TimeoutError(f"Second Source export timed out for {unit.mbc_id} ({unit.sub_part_code})")

        if downloaded_path.suffix.lower() not in (".xlsx", ".xlsm", ".xltx", ".xltm"):
            ext_path = downloaded_path.with_suffix(".xlsx")
            shutil.move(downloaded_path, ext_path)
            downloaded_path = ext_path

        clean_xlsx = unit_scratch / f"PLM_{unit.sub_part_code}.pure.xlsx"
        if is_macro_fn(downloaded_path) and convert_pure_xlsx_fn(downloaded_path, clean_xlsx):
            raw_source = clean_xlsx if clean_xlsx.exists() and clean_xlsx.stat().st_size > 0 else downloaded_path
        else:
            raw_source = downloaded_path

        expected_codes = tuple(c for c in (unit.sub_part_code, unit.mbc_id) if c)
        if not is_valid_raw_plm_excel(
            raw_source,
            expected_part_codes=expected_codes or None,
            require_root_level_zero=True,
        ):
            diag = inspect_raw_plm_excel_diagnostics(raw_source)
            raise InvalidPLMExportColumnsError(
                f"Invalid KTCT_Trong export for Second Source {unit.mbc_id}: {diag}"
            )

        raw_backup_dest.parent.mkdir(parents=True, exist_ok=True)
        tmp_bak = raw_backup_dest.with_suffix(".tmp.xlsx")
        shutil.copy2(raw_source, tmp_bak)
        tmp_bak.replace(raw_backup_dest)
        _close_right_command_panel(driver)
        return raw_backup_dest
    finally:
        if unit_scratch.exists():
            shutil.rmtree(unit_scratch, ignore_errors=True)


def prepare_second_source_standalone_rows(
    raw_unit_file: Path,
    unit: ResolvedSecondSourceUnit,
    *,
    prune_electrical: bool = True,
    apply_bolocbom: bool = True,
) -> List[List[Any]]:
    """Standardize raw unit export to 14 columns, normalize root ID, and apply unit BolocBom rules."""
    with tempfile.TemporaryDirectory() as tmp_dir_str:
        std_path = Path(tmp_dir_str) / f"PLM_{unit.sub_part_code}.xlsx"
        expected_codes = tuple(c for c in (unit.sub_part_code, unit.mbc_id) if c)
        _, std_final_c = standardize_plm_file(
            raw_unit_file,
            std_path,
            prune_electrical=prune_electrical,
            validate_item_names=True,
            expected_part_codes=expected_codes or None,
            require_root_level_zero=True,
        )
        if std_final_c < 2:
            raise InvalidPLMExportColumnsError(
                f"Empty TC24 export for Second Source {unit.mbc_id} ({unit.sub_part_code}) "
                f"after standardization/Cm0RemovedLine filtering."
            )

        # Normalize root Level-0 Item Id from MBC_xxxx / 1-3Vxxxx -> 10-char 3V... code
        wb = openpyxl.load_workbook(str(std_path))
        try:
            ws = wb.active or wb.worksheets[0]
            if ws.max_row >= 2:
                root_lvl = _parse_level_int(ws.cell(row=2, column=2).value)
                if root_lvl == 0:
                    ws.cell(row=2, column=4).value = unit.sub_part_code
            wb.save(str(std_path))
        finally:
            wb.close()

        if apply_bolocbom and unit.boloc_model:
            from src.core.model_pruner import ModelPruner

            live_pruner = ModelPruner(use_db=True)
            rules = live_pruner.get_rules_for_model(unit.boloc_model)
            if rules:
                live_pruner.prune_file(
                    input_path=std_path,
                    output_path=std_path,
                    model_name=unit.boloc_model,
                    rules=rules,
                    create_backup=False,
                )
            elif unit.boloc_model in OFFLINE_SECOND_SOURCE_UNIT_RULES:
                fb_rules = [
                    ModelRule(
                        item_name=r.get("item_name"),
                        match_mode=r.get("match_mode", "Full_name") or "Full_name",
                        part_code=r.get("part_code"),
                    )
                    for r in OFFLINE_SECOND_SOURCE_UNIT_RULES[unit.boloc_model]
                ]
                offline_pruner = ModelPruner(custom_rules={unit.boloc_model: fb_rules}, use_db=False)
                offline_pruner.prune_file(
                    input_path=std_path,
                    output_path=std_path,
                    model_name=unit.boloc_model,
                    rules=fb_rules,
                    create_backup=False,
                )

        wb_out = openpyxl.load_workbook(str(std_path), read_only=True, data_only=True)
        try:
            ws_out = wb_out.active or wb_out.worksheets[0]
            if hasattr(ws_out, "reset_dimensions"):
                ws_out.reset_dimensions()
            raw_rows_14 = [list(r)[:14] for r in ws_out.iter_rows(values_only=True)]
        finally:
            wb_out.close()

    if not raw_rows_14:
        return []

    rows_14: List[List[Any]] = [raw_rows_14[0]]
    for idx, row in enumerate(raw_rows_14[1:], start=1):
        padded = list(row) + [None] * max(0, 14 - len(row))
        padded[0] = idx
        rows_14.append(padded[:14])
    return rows_14


def save_standalone_second_source_files(
    prepared_units: Sequence[PreparedSecondSourceBOM],
    target_machine_dir: Optional[Path],
    dest_dir: Path,
    machine_part: str,
) -> List[Path]:
    """Write standalone 14-column Second Source BOM files inside <MachineDir>/SecondSource/."""
    if not prepared_units:
        return []

    if target_machine_dir is not None and target_machine_dir.is_dir():
        out_dir = target_machine_dir / "SecondSource"
    else:
        out_dir = Path(dest_dir) / "SecondSource" / machine_part

    out_dir.mkdir(parents=True, exist_ok=True)
    written: List[Path] = []
    seen_parts: set[str] = set()
    for prep in prepared_units:
        sub_code = prep.unit.sub_part_code.strip().upper()
        if not sub_code or sub_code in seen_parts or len(prep.standalone_rows_14) < 2:
            continue
        seen_parts.add(sub_code)
        out_file = out_dir / f"PLM_{sub_code}.xlsx"
        write_14_column_workbook(prep.standalone_rows_14, out_file)
        written.append(out_file)
    return written


def merge_second_sources_into_plm_file(
    main_plm_14_path: Path,
    prepared_units: Sequence[PreparedSecondSourceBOM],
) -> int:
    """Merge filtered Second Source subtrees right under each matching Level-2 parent row.

    Scales child quantities by parent Level-2 Quantity (e.g. 3x DRUM -> 3 * child_qty),
    sets Level = 2 + orig_level, marks '2nd BOM Flag' = 'True', and renumbers Home = 1..N.
    Idempotent if the 3V... Second Source root already follows that parent's subtree.
    """
    if not prepared_units or not Path(main_plm_14_path).is_file():
        return 0

    wb = openpyxl.load_workbook(str(main_plm_14_path), read_only=True, data_only=True)
    try:
        ws = wb.active or wb.worksheets[0]
        if hasattr(ws, "reset_dimensions"):
            ws.reset_dimensions()
        rows = [list(r)[:14] + [None] * max(0, 14 - len(r)) for r in ws.iter_rows(values_only=True)]
    finally:
        wb.close()

    if len(rows) < 2:
        return 0

    by_parent: Dict[str, List[PreparedSecondSourceBOM]] = {}
    for prep in prepared_units:
        if len(prep.standalone_rows_14) < 2:
            continue
        key = prep.unit.parent_part.strip().upper()
        by_parent.setdefault(key, []).append(prep)

    if not by_parent:
        return 0

    header = rows[0]
    data = rows[1:]
    new_data: List[List[Any]] = []
    merged_count = 0

    i = 0
    n = len(data)
    while i < n:
        cur_row = list(data[i])
        lvl = _parse_level_int(cur_row[1])
        pid = str(cur_row[3] or "").strip().upper()

        new_data.append(cur_row)
        i += 1

        if lvl != 2 or pid not in by_parent:
            continue

        # Copy existing Level >= 3 subtree (if any) before inserting Second Source unit(s)
        while i < n and _parse_level_int(data[i][1]) > 2:
            new_data.append(list(data[i]))
            i += 1

        parent_qty = _parse_qty_float(cur_row[5], default=1.0)

        # Idempotency check across all immediately following 2nd-source Level-2 subtrees
        existing_sub_codes: set[str] = set()
        scan_j = i
        while scan_j < n and _parse_level_int(data[scan_j][1]) >= 2:
            s_lvl = _parse_level_int(data[scan_j][1])
            s_flag = str(data[scan_j][7] or "").strip().lower()
            s_pid = str(data[scan_j][3] or "").strip().upper()
            if s_lvl == 2:
                if s_flag == "true" and s_pid:
                    existing_sub_codes.add(s_pid)
                    scan_j += 1
                    while scan_j < n and _parse_level_int(data[scan_j][1]) > 2:
                        scan_j += 1
                    continue
                break
            scan_j += 1

        for prep in by_parent[pid]:
            sub_code = prep.unit.sub_part_code.strip().upper()
            if sub_code in existing_sub_codes:
                continue

            unit_rows = prep.standalone_rows_14[1:]
            has_unit_children = len(unit_rows) > 1

            for r_offset, u_row in enumerate(unit_rows):
                clone = copy.deepcopy(list(u_row)[:14])
                if len(clone) < 14:
                    clone.extend([None] * (14 - len(clone)))
                orig_lvl = _parse_level_int(clone[1])
                clone[1] = 2 + orig_lvl
                clone[7] = "True"

                if r_offset == 0:
                    clone[3] = sub_code
                    clone[4] = "True" if has_unit_children else "False"
                    clone[5] = f"{parent_qty:.3f}"
                else:
                    child_qty = _parse_qty_float(clone[5], default=1.0)
                    clone[5] = f"{(child_qty * parent_qty):.3f}"

                new_data.append(clone)
            existing_sub_codes.add(sub_code)
            merged_count += 1

    if merged_count == 0:
        return 0

    final_rows: List[List[Any]] = [header]
    for home_idx, r in enumerate(new_data, start=1):
        r[0] = home_idx
        final_rows.append(r[:14])

    write_14_column_workbook(final_rows, main_plm_14_path)
    return merged_count
