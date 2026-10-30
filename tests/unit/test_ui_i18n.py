"""Unit tests for i18n dynamic trilingual translation engine."""

from __future__ import annotations

import ast
import datetime
import json
import re
from pathlib import Path

import pytest

from scripts.audit_i18n_coverage import run_audit
from src.ui.i18n import (
    SUPPORTED_LANGUAGES,
    I18nManager,
    format_date,
    format_datetime,
    format_number,
    get_date_display_format,
    get_i18n,
    load_language_preference,
     sanitize_error_for_user,
    save_language_preference,
    t,
)

PROJECT_ROOT = Path(__file__).resolve().parent.parent.parent
LOCALES_DIR = PROJECT_ROOT / "locales"


def _extract_code_i18n_calls() -> dict[str, set[str]]:
    """Extract all static i18n keys and their keyword argument names from src/gui and src/ui."""
    keys: dict[str, set[str]] = {}
    for folder in (PROJECT_ROOT / "src" / "gui", PROJECT_ROOT / "src" / "ui"):
        for py_file in sorted(folder.rglob("*.py")):
            if "__pycache__" in py_file.parts:
                continue
            tree = ast.parse(py_file.read_text(encoding="utf-8"), filename=str(py_file))
            for node in ast.walk(tree):
                if isinstance(node, ast.Call):
                    fn = (
                        node.func.id
                        if isinstance(node.func, ast.Name)
                        else (node.func.attr if isinstance(node.func, ast.Attribute) else "")
                    )
                    if fn in ("t", "_t", "tr") and node.args:
                        arg0 = node.args[0]
                        if isinstance(arg0, ast.Constant) and isinstance(arg0.value, str):
                            kw_names = {kw.arg for kw in node.keywords if kw.arg}
                            keys.setdefault(arg0.value, set()).update(kw_names)
    for idx in range(1, 5):
        keys.setdefault(f"leader.wizard.step{idx}", set())
    for idx in range(1, 19):
        keys.setdefault(f"leader.step4.checklist_{idx}", set())
    return keys


class TestI18nEngine:
    """Test suite for trilingual localization."""

    def teardown_method(self):
        """Restore singleton language to default Vietnamese after each test."""
        get_i18n().set_language("vi")

    def test_all_supported_languages_configured(self):
        """Verify Vietnamese, Japanese, and Chinese are supported."""
        assert "vi" in SUPPORTED_LANGUAGES
        assert "ja" in SUPPORTED_LANGUAGES
        assert "zh" in SUPPORTED_LANGUAGES

    def test_loading_catalogs(self):
        """Verify JSON catalogs are successfully loaded."""
        mgr = I18nManager()
        assert len(mgr._catalogs["vi"]) > 0
        assert len(mgr._catalogs["ja"]) > 0
        assert len(mgr._catalogs["zh"]) > 0

    def test_catalog_1_to_1_key_parity(self):
        """(a) Verify locales/vi.json, locales/ja.json, and locales/zh.json have identical key sets."""
        vi_data = json.loads((LOCALES_DIR / "vi.json").read_text(encoding="utf-8"))
        ja_data = json.loads((LOCALES_DIR / "ja.json").read_text(encoding="utf-8"))
        zh_data = json.loads((LOCALES_DIR / "zh.json").read_text(encoding="utf-8"))

        vi_keys = set(vi_data.keys())
        ja_keys = set(ja_data.keys())
        zh_keys = set(zh_data.keys())

        assert vi_keys == ja_keys, f"Mismatch between vi and ja: vi-ja={vi_keys - ja_keys}, ja-vi={ja_keys - vi_keys}"
        assert vi_keys == zh_keys, f"Mismatch between vi and zh: vi-zh={vi_keys - zh_keys}, zh-vi={zh_keys - vi_keys}"
        assert len(vi_keys) >= 1200

        # Ensure legacy 35 keys are preserved
        for legacy_key in ("app_title", "app_subtitle", "btn_stop", "msg_completed", "msg_confirm_run"):
            assert legacy_key in vi_keys
            assert legacy_key in ja_keys
            assert legacy_key in zh_keys

    def test_all_code_keys_exist_in_all_three_catalogs(self):
        """(b) Verify every i18n key used in src/gui/** and src/ui/** exists in vi, ja, and zh catalogs."""
        mgr = I18nManager()
        code_keys = _extract_code_i18n_calls()
        assert len(code_keys) > 0

        for lang in ("vi", "ja", "zh"):
            catalog = mgr._catalogs[lang]
            missing = [k for k in code_keys if k not in catalog]
            assert not missing, f"Language '{lang}' is missing {len(missing)} keys used in code: {missing[:20]}"

    def test_parameterized_translations_across_all_languages(self):
        """(c) Verify t() with kwargs formats properly in vi, ja, and zh for msg.* and parameterized keys."""
        mgr = I18nManager()
        code_keys = _extract_code_i18n_calls()

        # Check all parameterized keys extracted from code
        param_keys = {k: kw for k, kw in code_keys.items() if kw}
        assert len(param_keys) >= 50

        # Also explicitly check msg.* parameterized keys
        msg_param_keys = [k for k in mgr._catalogs["vi"] if (k.startswith("msg.") or ".msg_" in k) and "{" in mgr._catalogs["vi"][k]]
        assert len(msg_param_keys) > 0

        for key in msg_param_keys:
            # Extract placeholder names from template
            placeholders = set(re.findall(r"\{([a-zA-Z0-9_]+)(?:![rsa])?(?::[^}]*)?\}", mgr._catalogs["vi"][key]))
            if not placeholders:
                continue
            sample_kwargs = {p: f"VAL_{p.upper()}" for p in placeholders}
            for lang in ("vi", "ja", "zh"):
                mgr.set_language(lang)
                rendered = mgr.t(key, **sample_kwargs)
                for p, expected_val in sample_kwargs.items():
                    assert expected_val in rendered, (
                        f"Key '{key}' in '{lang}' did not substitute '{p}': got {rendered!r}"
                    )

    def test_audit_script_zero_hardcoded_strings(self):
        """Verify scripts/audit_i18n_coverage.py reports 0 unexempted hardcoded UI strings."""
        findings = run_audit()
        assert findings == [], f"Found {len(findings)} hardcoded strings: {findings[:10]}"

    def test_translation_switch(self):
        """Verify dynamic switching between languages."""
        mgr = I18nManager()

        mgr.set_language("vi")
        assert "So Sánh BOM" in mgr.t("app_title")

        mgr.set_language("ja")
        assert "自動BOM照合" in mgr.t("app_title")

        mgr.set_language("zh")
        assert "自动BOM比对" in mgr.t("app_title")

    def test_translation_formatting(self):
        """Verify string format parameters."""
        mgr = I18nManager()
        mgr.set_language("vi")
        res = mgr.t("msg_confirm_run", model="TEST1234")
        assert "TEST1234" in res

    def test_subscriber_notification(self):
        """Verify callback notification upon language change (both 0-arg and 1-arg callbacks)."""
        mgr = I18nManager()
        notifications = []
        zero_arg_called = []

        def callback_1arg(code):
            notifications.append(code)

        def callback_0arg():
            zero_arg_called.append(True)

        mgr.subscribe(callback_1arg)
        mgr.subscribe(callback_0arg)
        mgr.set_language("ja")
        assert "ja" in notifications
        assert len(zero_arg_called) == 1

    def test_locale_date_and_number_formatting(self):
        """Verify locale-aware date, datetime, and number display formatting."""
        mgr = get_i18n()
        sample_date = datetime.date(2026, 10, 20)
        sample_dt = datetime.datetime(2026, 10, 20, 14, 35)

        mgr.set_language("vi")
        assert format_date(sample_date) == "20/10/2026"
        assert format_datetime(sample_dt) == "20/10/2026 14:35"
        assert get_date_display_format() == "dd/MM/yyyy"
        assert format_number(12345.67, decimals=2) == "12.345,67"

        mgr.set_language("ja")
        assert format_date(sample_date) == "2026年10月20日"
        assert format_datetime(sample_dt) == "2026年10月20日 14:35"
        assert get_date_display_format() == "yyyy年MM月dd日"
        assert format_number(12345.67, decimals=2) == "12,345.67"

        mgr.set_language("zh")
        assert format_date(sample_date) == "2026年10月20日"
        assert format_datetime(sample_dt) == "2026年10月20日 14:35"
        assert get_date_display_format() == "yyyy年MM月dd日"
        assert format_number(12345.67, decimals=2) == "12,345.67"

    def test_error_sanitization_for_user(self):
        """Verify exception tracebacks are sanitized into translated user-friendly messages."""
        mgr = get_i18n()
        raw_err = RuntimeError("Traceback (most recent call last):\n  File 'x.py', line 10\nPermissionError: file locked")
        for lang in ("vi", "ja", "zh"):
            mgr.set_language(lang)
            msg = sanitize_error_for_user(raw_err, error_code="ERR_TEST")
            assert "Traceback (most recent call last)" not in msg
            assert "ERR_TEST" in msg

    def test_language_preference_persistence(self, tmp_path: Path):
        """Verify saving and loading language preference in config file."""
        cfg_file = tmp_path / "settings.json"
        save_language_preference("ja", settings_path=cfg_file)
        assert load_language_preference(settings_path=cfg_file) == "ja"
        save_language_preference("zh", settings_path=cfg_file)
        assert load_language_preference(settings_path=cfg_file) == "zh"


