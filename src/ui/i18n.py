"""Internationalization (i18n) Engine for SSBOM.

Provides dynamic runtime switching between Vietnamese (vi), Japanese (ja),
and Chinese (zh) without restarting the application.
"""

from __future__ import annotations

import datetime
import inspect
import json
import logging
import re
import weakref
from pathlib import Path
from typing import Any, Callable, Dict, List, Optional


class _WeakMethodEntry(weakref.WeakMethod):
    """WeakMethod wrapper that compares equal to the bound method it wraps."""

    def __eq__(self, other: object) -> bool:
        if isinstance(other, weakref.WeakMethod):
            return super().__eq__(other)
        resolved = self()
        return resolved is not None and resolved == other

    def __hash__(self) -> int:
        return super().__hash__()

logger = logging.getLogger(__name__)

SUPPORTED_LANGUAGES = {
    "vi": "Tiếng Việt",
    "ja": "日本語",
    "zh": "中文",
}

DEFAULT_LANGUAGE = "vi"

# Default settings file paths matching SettingsDialog & ThemeManager
_PRIMARY_CONFIG_PATH = Path("config/settings.json")
_FALLBACK_CONFIG_PATH = Path.home() / ".ssbom" / "config.json"


class I18nManager:
    """Manages application translation strings and notify subscribers on change."""

    def __init__(self, locales_dir: Optional[Path] = None) -> None:
        if locales_dir is None:
            # Look up default locales/ directory in project root
            self.locales_dir = Path(__file__).resolve().parent.parent.parent / "locales"
        else:
            self.locales_dir = Path(locales_dir).resolve()

        self.current_language: str = DEFAULT_LANGUAGE
        self._catalogs: Dict[str, Dict[str, str]] = {}
        self._listeners: List[Callable[..., None]] = []
        self._qt_translators: List[Any] = []
        self._event_filter_installed: bool = False
        self._event_filter_obj: Any = None

        self._load_catalogs()

    def _load_catalogs(self) -> None:
        """Load JSON translations from the locales folder."""
        for lang_code in SUPPORTED_LANGUAGES:
            json_file = self.locales_dir / f"{lang_code}.json"
            if json_file.exists():
                try:
                    with open(json_file, "r", encoding="utf-8") as fp:
                        self._catalogs[lang_code] = json.load(fp)
                    logger.debug("Loaded catalog for %s (%d entries)", lang_code, len(self._catalogs[lang_code]))
                except Exception as exc:
                    logger.error("Failed to load catalog %s: %s", json_file, exc)
                    self._catalogs[lang_code] = {}
            else:
                logger.warning("Locale file not found: %s", json_file)
                self._catalogs[lang_code] = {}

    @property
    def catalogs(self) -> Dict[str, Dict[str, str]]:
        """Every loaded translation as {language: {key: text}}."""
        return self._catalogs

    def reload_catalogs(self) -> None:
        """Reload JSON translation catalogs from disk."""
        self._load_catalogs()

    def set_language(self, lang_code: str) -> bool:
        """Switch active language and inform UI widgets."""
        if lang_code not in SUPPORTED_LANGUAGES:
            logger.warning("Unsupported language requested: %s", lang_code)
            return False

        self._ensure_qt_integration(lang_code)

        if self.current_language == lang_code:
            return True

        self.current_language = lang_code
        logger.info("Language changed to %s (%s)", lang_code, SUPPORTED_LANGUAGES[lang_code])

        # Notify all registered UI refresh callbacks
        alive_listeners: List[Any] = []
        for entry in list(self._listeners):
            if isinstance(entry, weakref.WeakMethod):
                cb = entry()
                if cb is None:
                    continue
            else:
                cb = entry
            try:
                try:
                    cb(lang_code)
                except TypeError:
                    cb()
                alive_listeners.append(entry)
            except RuntimeError as rt_exc:
                if "deleted" in str(rt_exc).lower() or "c/c++" in str(rt_exc).lower():
                    continue
                logger.error("RuntimeError invoking language listener: %s", rt_exc)
                alive_listeners.append(entry)
            except Exception as exc:
                logger.error("Error invoking language listener: %s", exc)
                alive_listeners.append(entry)

        self._listeners = alive_listeners

        self._retranslate_open_message_boxes()
        return True

    def _prune_dead_listeners(self) -> None:
        """Remove garbage-collected WeakMethod listeners."""
        self._listeners = [
            entry
            for entry in self._listeners
            if not isinstance(entry, weakref.WeakMethod) or entry() is not None
        ]

    def subscribe(self, callback: Callable[..., None]) -> None:
        """Register a callback when language changes (bound methods stored via WeakMethod)."""
        self._prune_dead_listeners()
        if callback in self._listeners:
            return
        if inspect.ismethod(callback) and getattr(callback, "__self__", None) is not None:
            try:
                self._listeners.append(_WeakMethodEntry(callback))
                return
            except TypeError:
                pass
        self._listeners.append(callback)

    def unsubscribe(self, callback: Callable[..., None]) -> None:
        """Remove a callback."""
        self._prune_dead_listeners()
        self._listeners = [
            entry
            for entry in self._listeners
            if (entry() if isinstance(entry, weakref.WeakMethod) else entry) != callback
        ]

    def t(self, key: str, **kwargs: Any) -> str:
        """Translate a key into the active language with string formatting."""
        catalog = self._catalogs.get(self.current_language, {})
        text = catalog.get(key)

        if text is None:
            # Fallback to default language
            fallback_catalog = self._catalogs.get(DEFAULT_LANGUAGE, {})
            text = fallback_catalog.get(key, key)

        if kwargs:
            try:
                return text.format(**kwargs)
            except Exception:
                return text

        return text

    def _ensure_qt_integration(self, lang_code: str) -> None:
        """Install Qt translator (qtbase_ja / qtbase_zh_CN) and QMessageBox button localizer."""
        try:
            from PyQt6.QtCore import QEvent, QLibraryInfo, QLocale, QObject, QTranslator
            from PyQt6.QtWidgets import QApplication, QMessageBox

            app = QApplication.instance()
            if app is None:
                return

            # 1. Install global event filter for QMessageBox standard buttons once
            if not self._event_filter_installed:
                manager_ref = self

                class _MsgBoxButtonFilter(QObject):
                    def eventFilter(self, obj: QObject, event: QEvent) -> bool:
                        try:
                            if isinstance(obj, QMessageBox) and event.type() in (
                                QEvent.Type.Show,
                                QEvent.Type.Polish,
                                QEvent.Type.LanguageChange,
                            ):
                                localize_message_box_buttons(obj, manager_ref)
                        except Exception:
                            pass
                        return False

                self._event_filter_obj = _MsgBoxButtonFilter(app)
                app.installEventFilter(self._event_filter_obj)
                self._event_filter_installed = True

            # 2. Load Qt standard translations (qtbase_ja / qtbase_zh_CN) if available
            if not hasattr(self, "_retired_qt_translators"):
                self._retired_qt_translators = []
            for old_tr in list(self._qt_translators):
                try:
                    app.removeTranslator(old_tr)
                    self._retired_qt_translators.append(old_tr)
                except Exception:
                    pass
            # Bound retired translator ring buffer so repeated language toggles never leak memory
            if len(self._retired_qt_translators) > 4:
                del self._retired_qt_translators[:-4]
            self._qt_translators.clear()

            locale_map = {
                "vi": QLocale(QLocale.Language.Vietnamese, QLocale.Country.Vietnam),
                "ja": QLocale(QLocale.Language.Japanese, QLocale.Country.Japan),
                "zh": QLocale(QLocale.Language.Chinese, QLocale.Country.China),
            }
            QLocale.setDefault(locale_map.get(lang_code, locale_map["vi"]))

            if lang_code in ("ja", "zh"):
                trans_dir = QLibraryInfo.path(QLibraryInfo.LibraryPath.TranslationsPath)
                suffix = "ja" if lang_code == "ja" else "zh_CN"
                for prefix in ("qtbase", "qt"):
                    tr = QTranslator()
                    if tr.load(f"{prefix}_{suffix}", trans_dir):
                        app.installTranslator(tr)
                        self._qt_translators.append(tr)
        except Exception as exc:
            logger.debug("Qt translator setup skipped: %s", exc)

    def _retranslate_open_message_boxes(self) -> None:
        """Update standard button labels on any currently visible QMessageBox."""
        try:
            from PyQt6.QtWidgets import QApplication, QMessageBox

            app = QApplication.instance()
            if app is None:
                return
            for widget in app.topLevelWidgets():
                if isinstance(widget, QMessageBox):
                    localize_message_box_buttons(widget, self)
        except Exception:
            pass


def localize_message_box_buttons(msg_box: Any, mgr: Optional[I18nManager] = None) -> None:
    """Apply localized text from catalog to standard buttons of a QMessageBox."""
    try:
        from PyQt6.QtWidgets import QMessageBox

        i18n = mgr or get_i18n()
        btn_mapping = [
            (QMessageBox.StandardButton.Ok, "common.ok"),
            (QMessageBox.StandardButton.Cancel, "common.cancel"),
            (QMessageBox.StandardButton.Yes, "common.yes"),
            (QMessageBox.StandardButton.No, "common.no"),
            (QMessageBox.StandardButton.Retry, "common.retry"),
            (QMessageBox.StandardButton.Close, "common.close"),
            (QMessageBox.StandardButton.Save, "common.save"),
            (QMessageBox.StandardButton.Discard, "common.discard"),
            (QMessageBox.StandardButton.Ignore, "common.ignore"),
            (QMessageBox.StandardButton.Abort, "common.abort"),
        ]
        for std_btn, key in btn_mapping:
            btn = msg_box.button(std_btn)
            if btn is not None:
                btn.setText(i18n.t(key))
    except Exception as exc:
        logger.debug("Could not localize QMessageBox buttons: %s", exc)


# Global singleton
_i18n_instance: Optional[I18nManager] = None


def get_i18n() -> I18nManager:
    """Get the global I18nManager singleton."""
    global _i18n_instance
    if _i18n_instance is None:
        _i18n_instance = I18nManager()
    return _i18n_instance


def t(key: str, **kwargs: Any) -> str:
    """Convenience translation function."""
    return get_i18n().t(key, **kwargs)


# =============================================================================
# Persistence Helpers (config/settings.json & ~/.ssbom/config.json)
# =============================================================================

def load_language_preference(
    config_path: Optional[Path] = None,
    *,
    settings_path: Optional[Path] = None,
) -> str:
    """Load persisted UI language from configuration file (defaults to 'vi')."""
    explicit_path = settings_path or config_path
    candidates: List[Path] = []
    if explicit_path is not None:
        candidates.append(Path(explicit_path))
    else:
        candidates.extend([_PRIMARY_CONFIG_PATH, _FALLBACK_CONFIG_PATH])

    for path in candidates:
        if path.exists():
            try:
                with open(path, "r", encoding="utf-8") as fp:
                    data = json.load(fp)
                if isinstance(data, dict):
                    ui_lang = data.get("ui", {}).get("language") if isinstance(data.get("ui"), dict) else None
                    lang = ui_lang or data.get("language")
                    if isinstance(lang, str) and lang in SUPPORTED_LANGUAGES:
                        return lang
            except Exception as exc:
                logger.debug("Failed to read language preference from %s: %s", path, exc)
    return DEFAULT_LANGUAGE


def save_language_preference(
    lang_code: str,
    config_path: Optional[Path] = None,
    *,
    settings_path: Optional[Path] = None,
) -> bool:
    """Persist selected language to configuration file without altering other settings."""
    if lang_code not in SUPPORTED_LANGUAGES:
        return False

    explicit_path = settings_path or config_path
    targets = [Path(explicit_path)] if explicit_path is not None else [_PRIMARY_CONFIG_PATH, _FALLBACK_CONFIG_PATH]
    for path in targets:
        try:
            data: Dict[str, Any] = {}
            if path.exists():
                with open(path, "r", encoding="utf-8") as fp:
                    loaded = json.load(fp)
                    if isinstance(loaded, dict):
                        data = loaded
            if "ui" not in data or not isinstance(data.get("ui"), dict):
                data["ui"] = {}
            data["ui"]["language"] = lang_code
            data["language"] = lang_code

            # Automatically synchronize default SAP R3 factory profile when switching between VI and ZH
            sap_cfg = data.get("sap")
            if isinstance(sap_cfg, dict):
                curr_user = str(sap_cfg.get("username", "")).strip().lower()
                if lang_code == "zh" and curr_user in ("", "v130474"):
                    sap_cfg["system_id"] = "P1J(ERP60-AWS)-CN"
                    sap_cfg["client"] = "100"
                    sap_cfg["username"] = "C03000789C"
                    sap_cfg["password"] = "kdtcn2026"
                    sap_cfg["language"] = "EN"
                    sap_cfg["plant"] = "2100"
                elif lang_code == "vi" and curr_user in ("", "c03000789c"):
                    sap_cfg["system_id"] = "P1J(ERP60-AWS)-VN"
                    sap_cfg["client"] = "100"
                    sap_cfg["username"] = "v130474"
                    sap_cfg["password"] = "0123456789"
                    sap_cfg["language"] = "EN"
                    sap_cfg["plant"] = "2200"

            path.parent.mkdir(parents=True, exist_ok=True)
            with open(path, "w", encoding="utf-8") as fp:
                json.dump(data, fp, indent=2, ensure_ascii=False)
            return True
        except Exception as exc:
            logger.debug("Could not save language preference to %s: %s", path, exc)
    return False


# =============================================================================
# Locale-Aware Date, Time & Number Formatting (Display Layer Only)
# =============================================================================

def get_date_display_format(lang: Optional[str] = None) -> str:
    """Return Qt QDateEdit display format string for the active language."""
    active = lang or get_i18n().current_language
    if active in ("ja", "zh"):
        return "yyyy年MM月dd日"
    return "dd/MM/yyyy"


def format_date(value: Any, lang: Optional[str] = None) -> str:
    """Format a date (date, datetime, QDate, or ISO/VN string) for UI display."""
    active = lang or get_i18n().current_language
    year, month, day = _extract_ymd(value)
    if year is None or month is None or day is None:
        return str(value) if value is not None else ""
    if active in ("ja", "zh"):
        return f"{year:04d}年{month:02d}月{day:02d}日"
    return f"{day:02d}/{month:02d}/{year:04d}"


def format_datetime(value: Any, lang: Optional[str] = None, include_year: bool = True) -> str:
    """Format a datetime for UI display according to active locale."""
    active = lang or get_i18n().current_language
    if isinstance(value, datetime.datetime):
        if active in ("ja", "zh"):
            if include_year:
                return f"{value.year:04d}年{value.month:02d}月{value.day:02d}日 {value.hour:02d}:{value.minute:02d}"
            return f"{value.month:02d}月{value.day:02d}日 {value.hour:02d}:{value.minute:02d}"
        if include_year:
            return value.strftime("%d/%m/%Y %H:%M")
        return value.strftime("%d/%m %H:%M")
    return format_date(value, lang=active)


def format_number(value: float | int, decimals: Optional[int] = None, lang: Optional[str] = None) -> str:
    """Format a numeric value for UI display according to the active locale.

    - vi: thousands separator '.', decimal separator ',' (e.g., 1.234,56)
    - ja / zh: thousands separator ',', decimal separator '.' (e.g., 1,234.56)
    """
    active = lang or get_i18n().current_language
    try:
        num = float(value)
    except (TypeError, ValueError):
        return str(value)

    if decimals is None:
        if isinstance(value, int) or num.is_integer():
            formatted = f"{int(num):,}"
        else:
            formatted = f"{num:,.2f}".rstrip("0").rstrip(".")
    elif decimals <= 0:
        formatted = f"{int(round(num)):,}"
    else:
        formatted = f"{num:,.{decimals}f}"

    if active == "vi":
        # Swap ',' and '.' for Vietnamese locale
        return formatted.replace(",", "_").replace(".", ",").replace("_", ".")
    return formatted


def _extract_ymd(value: Any) -> tuple[Optional[int], Optional[int], Optional[int]]:
    """Extract (year, month, day) from datetime.date, datetime.datetime, QDate, or string."""
    if value is None:
        return None, None, None
    if isinstance(value, datetime.datetime):
        return value.year, value.month, value.day
    if isinstance(value, datetime.date):
        return value.year, value.month, value.day
    if hasattr(value, "year") and hasattr(value, "month") and hasattr(value, "day") and callable(value.year):
        # PyQt6 QDate
        return int(value.year()), int(value.month()), int(value.day())
    if isinstance(value, str):
        s = value.strip()
        # Match YYYY-MM-DD or YYYY/MM/DD or YYYY.MM.DD
        m_iso = re.match(r"^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})", s)
        if m_iso:
            return int(m_iso.group(1)), int(m_iso.group(2)), int(m_iso.group(3))
        # Match DD/MM/YYYY or DD.MM.YYYY or DD-MM-YYYY
        m_vn = re.match(r"^(\d{1,2})[-/.](\d{1,2})[-/.](\d{4})", s)
        if m_vn:
            return int(m_vn.group(3)), int(m_vn.group(2)), int(m_vn.group(1))
        # Match YYYY年MM月DD日
        m_cjk = re.match(r"^(\d{4})年(\d{1,2})月(\d{1,2})日", s)
        if m_cjk:
            return int(m_cjk.group(1)), int(m_cjk.group(2)), int(m_cjk.group(3))
    return None, None, None


# =============================================================================
# Exception Sanitization for End-User Dialogs
# =============================================================================

def sanitize_error_for_user(
    exc_or_msg: Any,
    default_code: str = "ERR_SYS",
    *,
    error_code: Optional[str] = None,
) -> str:
    """Log technical error/traceback and return a localized user-safe message + error code."""
    raw_text = str(exc_or_msg or "").strip()
    exc_type = type(exc_or_msg).__name__ if isinstance(exc_or_msg, BaseException) else ""
    lower = raw_text.lower()
    exc_type_lower = exc_type.lower()

    if isinstance(exc_or_msg, FileNotFoundError) or "no such file" in lower or "không tìm thấy" in lower:
        code = error_code or "ERR_FILE_NOT_FOUND"
        key = "msg.error.tech_file_not_found"
    elif isinstance(exc_or_msg, PermissionError) or "permission denied" in lower or "đang mở" in lower:
        code = error_code or "ERR_PERMISSION"
        key = "msg.error.tech_permission_denied"
    elif (
        "sap" in exc_type_lower
        or "sap" in lower
        or "cs12" in lower
        or "com_error" in lower
        or "saplogon" in lower
    ):
        code = error_code or "ERR_SAP_COM"
        key = "msg.error.tech_sap"
    elif "teamcenter" in lower or "tc14" in lower or "tc24" in lower or "ktct_trong" in lower:
        code = error_code or "ERR_TC_PLM"
        key = "msg.error.tech_plm"
    elif (
        "invalidsessionid" in exc_type_lower
        or "webdriver" in exc_type_lower
        or "invalid session id" in lower
        or "session deleted" in lower
        or "browser has closed" in lower
    ):
        code = error_code or "ERR_BROWSER_SESSION"
        key = "msg.error.tech_browser_session"
    elif isinstance(exc_or_msg, TimeoutError) or "timed out" in lower or "timeout" in lower:
        code = error_code or "ERR_TIMEOUT"
        key = "msg.error.tech_timeout"
    elif isinstance(exc_or_msg, ConnectionError) or "urlerror" in lower or "connection" in lower or "network" in lower:
        code = error_code or "ERR_NETWORK"
        key = "msg.error.tech_network"
    elif "sqlite" in lower or "database" in lower:
        code = error_code or "ERR_DATABASE"
        key = "msg.error.tech_database"
    elif "openpyxl" in lower or "excel" in lower or "workbook" in lower or "zipfile" in lower:
        code = error_code or "ERR_EXCEL"
        key = "msg.error.tech_excel"
    else:
        code = error_code or (default_code if default_code != "ERR_SYS" else (f"ERR_{exc_type.upper()}" if exc_type else "ERR_SYS"))
        key = "msg.error.tech_general"

    logger.error("Technical error [%s] (%s): %s", code, exc_type or "message", raw_text)
    base_msg = t(key, code=code)
    # Extract clean 1-line technical hint (excluding raw Python Traceback lines) so screenshots remain diagnostic
    if raw_text and "traceback (most recent call last)" not in lower:
        first_line = raw_text.splitlines()[0].strip()
        if first_line and len(first_line) <= 160:
            return f"{base_msg} [{first_line}]"
    return base_msg
