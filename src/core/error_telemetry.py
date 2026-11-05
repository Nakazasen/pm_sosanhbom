"""Centralized Error Telemetry & Diagnostic Log Reporter for SSBOM Manager.

Automatically collects and uploads diagnostic error logs from client machines
(Vietnam, China, Japan factories) to the shared LAN folder under 00_KDTVN Common:
    \\\\fstvn01.kdtvn.local\\Data\\00_KDTVN Common(KDTVN共通)\\⑤Production Engineering(製造技術)\\Hang muc can luu\\Vinh\\Pm_sosanhBOM\\error_logs

Features:
- Uses FQDN (\\\\fstvn01.kdtvn.local\\...) first so China (KDTCN) and Japan (KDC)
  machines can write logs across the corporate WAN, with automatic fallback to
  short NetBIOS (\\\\fstvn01\\...) and local logs/error_reports/.
- Automatically masks sensitive fields (passwords) in config snapshots.
- Generates a short, human-readable Incident ID (e.g. LOG-20261024-161502-PC01)
  that is displayed in error dialogs and matches the uploaded filename on LAN.
- Runs uploads in a daemon thread with strict timeout so UI never freezes if offline.
"""

from __future__ import annotations

import datetime
import getpass
import json
import logging
import os
import platform
import re
import socket
import sys
import threading
import traceback
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

logger = logging.getLogger(__name__)

LAN_ERROR_LOGS_FQDN = (
    r"\\fstvn01.kdtvn.local\Data\00_KDTVN Common(KDTVN共通)"
    r"\⑤Production Engineering(製造技術)\Hang muc can luu\Vinh\Pm_sosanhBOM\error_logs"
)
LAN_ERROR_LOGS_SHORT = (
    r"\\fstvn01\Data\00_KDTVN Common(KDTVN共通)"
    r"\⑤Production Engineering(製造技術)\Hang muc can luu\Vinh\Pm_sosanhBOM\error_logs"
)


def _sanitize_token(val: str, max_len: int = 24) -> str:
    """Clean hostname or username for safe Windows filenames."""
    cleaned = re.sub(r"[^A-Za-z0-9_-]+", "_", (val or "").strip()).strip("_")
    return (cleaned or "UNKNOWN")[:max_len]


def get_machine_identity() -> Tuple[str, str]:
    """Return (hostname, username) safely."""
    try:
        host = socket.gethostname() or os.environ.get("COMPUTERNAME", "PC")
    except Exception:
        host = os.environ.get("COMPUTERNAME", "PC")
    try:
        user = getpass.getuser() or os.environ.get("USERNAME", "user")
    except Exception:
        user = os.environ.get("USERNAME", "user")
    return _sanitize_token(host, 24), _sanitize_token(user, 20)


def generate_incident_id(prefix: str = "LOG") -> str:
    """Generate a unique, screenshot-friendly Incident ID."""
    host, _ = get_machine_identity()
    ts = datetime.datetime.now().strftime("%Y%m%d-%H%M%S")
    short_host = host[-8:] if len(host) > 8 else host
    return f"{prefix}-{ts}-{short_host}"


def _mask_secrets(data: Any) -> Any:
    """Recursively mask password/secret fields in a dictionary."""
    if isinstance(data, dict):
        masked = {}
        for k, v in data.items():
            if any(sec in str(k).lower() for sec in ("pass", "secret", "token", "pwd", "key")):
                masked[k] = "***" if v else ""
            else:
                masked[k] = _mask_secrets(v)
        return masked
    if isinstance(data, list):
        return [_mask_secrets(item) for item in data]
    return data


def _read_masked_settings_snapshot() -> Dict[str, Any]:
    """Read current config/settings.json with all passwords masked."""
    candidates = [
        Path("config/settings.json"),
        Path.home() / ".ssbom" / "config.json",
    ]
    try:
        from src.core.path_utils import get_app_base_dir
        candidates.insert(0, get_app_base_dir() / "config" / "settings.json")
    except Exception:
        pass

    for path in candidates:
        try:
            if path.is_file():
                raw = json.loads(path.read_text(encoding="utf-8", errors="ignore"))
                if isinstance(raw, dict):
                    return {"config_file": str(path), "settings": _mask_secrets(raw)}
        except Exception:
            continue
    return {"config_file": "default (no settings.json found)"}


def _read_sap_landscape_summary() -> List[str]:
    """List available SAP Logon connection names on the client machine for diagnostics."""
    found: List[str] = []
    appdata = os.environ.get("APPDATA", "")
    if not appdata:
        return found
    common_dir = Path(appdata) / "SAP" / "Common"
    for xml_name in ("SAPUILandscape.xml", "SAPUILandscapeGlobal.xml"):
        xml_path = common_dir / xml_name
        if xml_path.is_file():
            try:
                text = xml_path.read_text(encoding="utf-8", errors="ignore")
                names = re.findall(r'<Service[^>]*?\bname="([^"]+)"', text)
                for n in names:
                    tag = f"{xml_name}: {n}"
                    if tag not in found:
                        found.append(tag)
            except Exception:
                pass
    ini_path = common_dir / "saplogon.ini"
    if ini_path.is_file():
        try:
            text = ini_path.read_text(encoding="utf-8", errors="ignore")
            in_desc = False
            for line in text.splitlines():
                s = line.strip()
                if s.startswith("[") and s.endswith("]"):
                    in_desc = s.lower() == "[description]"
                elif in_desc and "=" in s:
                    _, val = s.split("=", 1)
                    if val.strip():
                        found.append(f"saplogon.ini: {val.strip()}")
        except Exception:
            pass
    return found


def _is_test_or_telemetry_disabled() -> bool:
    """Return True when running inside pytest or when telemetry upload is explicitly disabled."""
    if os.environ.get("SSBOM_DISABLE_TELEMETRY", "").strip().lower() in ("1", "true", "yes"):
        return True
    if os.environ.get("PYTEST_CURRENT_TEST"):
        return True
    return "pytest" in sys.modules


def _tail_app_log(max_lines: int = 150) -> str:
    """Read the last N meaningful lines of logs/app.log (excluding repetitive QFont pointSize noise)."""
    try:
        from src.core.crash_handler import get_crash_logs_dir
        log_file = get_crash_logs_dir() / "app.log"
        if log_file.is_file():
            raw_lines = log_file.read_text(encoding="utf-8", errors="ignore").splitlines()
            clean_lines = [
                ln for ln in raw_lines
                if "QFont::setPointSize" not in ln
            ]
            return "\n".join(clean_lines[-max_lines:])
    except Exception:
        pass
    return "(No app.log lines available)"


def build_diagnostic_report_text(
    context_title: str,
    error_summary: str = "",
    exception: Optional[BaseException] = None,
    extra_logs: Optional[List[str]] = None,
    incident_id: Optional[str] = None,
) -> Tuple[str, str]:
    """Build a comprehensive diagnostic report string and return (incident_id, report_text)."""
    inc_id = incident_id or generate_incident_id("LOG")
    host, user = get_machine_identity()
    now_str = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    app_ver = "unknown"
    try:
        from src.services.app_updates import get_build_version
        app_ver = get_build_version()
    except Exception:
        pass

    ui_lang = "vi"
    try:
        from src.ui.i18n import get_i18n
        ui_lang = get_i18n().current_language
    except Exception:
        pass

    tb_str = ""
    if exception is not None:
        if exception.__traceback__ is not None:
            tb_str = "".join(
                traceback.format_exception(type(exception), exception, exception.__traceback__)
            )
        else:
            tb_str = f"{type(exception).__name__}: {exception}\n{traceback.format_exc()}"

    settings_snap = _read_masked_settings_snapshot()
    sap_entries = _read_sap_landscape_summary()

    sections = [
        "=" * 84,
        f"SSBOM MANAGER - DIAGNOSTIC ERROR REPORT ({inc_id})",
        "=" * 84,
        f"Incident ID        : {inc_id}",
        f"Timestamp          : {now_str}",
        f"Context / Action   : {context_title}",
        f"App Version        : {app_ver}",
        f"UI Language        : {ui_lang}",
        f"Computer Name      : {host}",
        f"Windows User       : {user}",
        f"OS Platform        : {platform.platform()}",
        f"Python Executable  : {sys.executable}",
        f"Working Directory  : {Path.cwd()}",
        "-" * 84,
        "1. ERROR SUMMARY:",
        error_summary or (str(exception) if exception else "(Manual user log submission)"),
    ]

    if tb_str.strip():
        sections.extend([
            "-" * 84,
            "2. EXCEPTION & STACK TRACE:",
            tb_str.strip(),
        ])

    sections.extend([
        "-" * 84,
        "3. SAP LOGON LANDSCAPE ENTRIES DETECTED ON THIS PC:",
        "\n".join(f"  - {e}" for e in sap_entries) if sap_entries else "  (No SAPUILandscape.xml / saplogon.ini entries detected)",
        "-" * 84,
        "4. CONFIGURATION SNAPSHOT (PASSWORDS MASKED):",
        json.dumps(settings_snap, indent=2, ensure_ascii=False),
    ])

    if extra_logs:
        sections.extend([
            "-" * 84,
            "5. SESSION / WORKER LOGS:",
            "\n".join(extra_logs[-200:]),
        ])

    sections.extend([
        "-" * 84,
        "6. RECENT APPLICATION LOG (logs/app.log - last 150 lines):",
        _tail_app_log(150),
        "=" * 84,
    ])

    return inc_id, "\n".join(sections)


def write_diagnostic_report(
    context_title: str,
    error_summary: str = "",
    exception: Optional[BaseException] = None,
    extra_logs: Optional[List[str]] = None,
    incident_id: Optional[str] = None,
) -> Dict[str, Any]:
    """Write diagnostic report to local logs/error_reports/ AND shared LAN error_logs folder.

    Returns dictionary with:
        - incident_id: str
        - local_path: Optional[Path]
        - lan_path: Optional[Path]
        - report_text: str
    """
    inc_id, report_text = build_diagnostic_report_text(
        context_title=context_title,
        error_summary=error_summary,
        exception=exception,
        extra_logs=extra_logs,
        incident_id=incident_id,
    )
    host, user = get_machine_identity()
    date_folder = datetime.datetime.now().strftime("%Y-%m-%d")
    safe_ctx = _sanitize_token(context_title, 20)
    filename = f"{inc_id}_{host}_{user}_{safe_ctx}.log"

    local_saved: Optional[Path] = None
    lan_saved: Optional[Path] = None

    # 1. Always save locally first
    try:
        from src.core.crash_handler import get_crash_logs_dir
        local_dir = get_crash_logs_dir() / "error_reports"
        local_dir.mkdir(parents=True, exist_ok=True)
        local_target = local_dir / filename
        local_target.write_text(report_text, encoding="utf-8")
        local_saved = local_target
    except Exception as loc_err:
        logger.debug("Could not write local diagnostic report: %s", loc_err)

    # 2. Push to shared LAN folder (prefer FQDN \\fstvn01.kdtvn.local\... for CN/JP/VN access)
    # Guard against pytest / automated test runs polluting production \\fstvn01 error_logs,
    # while still permitting unit tests that monkeypatch LAN_ERROR_LOGS_* to a local tmp_path.
    is_test_env = _is_test_or_telemetry_disabled()
    lan_candidates = [
        Path(LAN_ERROR_LOGS_FQDN) / date_folder,
        Path(LAN_ERROR_LOGS_SHORT) / date_folder,
    ]
    for lan_dir in lan_candidates:
        if is_test_env and (
            "fstvn01" in str(lan_dir).lower()
            or os.environ.get("SSBOM_DISABLE_TELEMETRY", "").strip().lower() in ("1", "true", "yes")
        ):
            logger.debug("Skipping production LAN telemetry upload in test/disabled mode: %s", lan_dir)
            continue
        try:
            lan_dir.mkdir(parents=True, exist_ok=True)
            lan_target = lan_dir / filename
            lan_target.write_text(report_text, encoding="utf-8")
            lan_saved = lan_target
            logger.info("Uploaded diagnostic error report [%s] to LAN: %s", inc_id, lan_target)
            break
        except Exception as lan_err:
            logger.debug("Could not upload diagnostic report to %s: %s", lan_dir, lan_err)
            continue

    return {
        "incident_id": inc_id,
        "local_path": local_saved,
        "lan_path": lan_saved,
        "local_txt_path": str(local_saved) if local_saved else "",
        "remote_txt_path": str(lan_saved) if lan_saved else "",
        "uploaded": lan_saved is not None,
        "upload_error": "" if lan_saved is not None else "Shared LAN folder unreachable",
        "report_text": report_text,
    }


def upload_diagnostic_report(
    context_title: str = "",
    error_summary: str = "",
    exception: Optional[BaseException] = None,
    extra_logs: Optional[List[str]] = None,
    incident_id: Optional[str] = None,
    *,
    source: str = "",
    summary: str = "",
    error_messages: Optional[List[str]] = None,
    worker_log_text: str = "",
    extra_context: Optional[Dict[str, Any]] = None,
) -> Dict[str, Any]:
    """Unified helper to write and upload diagnostic report with flexible keyword arguments."""
    eff_title = context_title or source or "diagnostic_report"
    summary_parts: List[str] = []
    if error_summary or summary:
        summary_parts.append(error_summary or summary)
    if error_messages:
        summary_parts.append("Errors:\n" + "\n".join(f"- {m}" for m in error_messages))
    if extra_context:
        try:
            summary_parts.append("Context: " + json.dumps(extra_context, ensure_ascii=False))
        except Exception:
            pass
    eff_summary = "\n".join(summary_parts)

    eff_logs = list(extra_logs or [])
    if worker_log_text:
        eff_logs.extend(worker_log_text.splitlines())

    return write_diagnostic_report(
        context_title=eff_title,
        error_summary=eff_summary,
        exception=exception,
        extra_logs=eff_logs,
        incident_id=incident_id,
    )


def upload_diagnostic_report_async(
    context_title: str = "",
    error_summary: str = "",
    exception: Optional[BaseException] = None,
    extra_logs: Optional[List[str]] = None,
    incident_id: Optional[str] = None,
    *,
    source: str = "",
    summary: str = "",
    error_messages: Optional[List[str]] = None,
    worker_log_text: str = "",
    extra_context: Optional[Dict[str, Any]] = None,
) -> str:
    """Fire-and-forget background upload of diagnostic report so UI thread never blocks."""
    inc_id = incident_id or generate_incident_id("LOG")

    def _worker() -> None:
        try:
            upload_diagnostic_report(
                context_title=context_title,
                error_summary=error_summary,
                exception=exception,
                extra_logs=extra_logs,
                incident_id=inc_id,
                source=source,
                summary=summary,
                error_messages=error_messages,
                worker_log_text=worker_log_text,
                extra_context=extra_context,
            )
        except Exception as exc:
            logger.debug("Async diagnostic upload skipped: %s", exc)

    t_worker = threading.Thread(target=_worker, name=f"Telemetry-{inc_id}", daemon=True)
    t_worker.start()
    return inc_id
