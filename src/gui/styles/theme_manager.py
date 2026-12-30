"""ThemeManager for SSBOM Application.

Coordinates centralized theming, stylesheet hot-reloading, SVG iconography tinting,
and persistent theme configuration between Light (Slate Industrial) and Dark (Industrial Dark Mode).
"""

from __future__ import annotations

import json
import logging
import os
import sys
import threading
from pathlib import Path
from typing import Any

from PyQt6.QtCore import QByteArray, QObject, QSize, Qt, pyqtSignal
from PyQt6.QtGui import QColor, QIcon, QPainter, QPalette, QPixmap
from PyQt6.QtSvg import QSvgRenderer
from PyQt6.QtWidgets import QApplication

from src.gui.styles.tokens import (
    COLOR_DARK_BG_CANVAS,
    COLOR_DARK_BORDER_GRID,
    COLOR_DARK_BRAND_PRIMARY,
    COLOR_DARK_HEADER_BG,
    COLOR_DARK_ROW_SELECTED,
    COLOR_DARK_SURFACE,
    COLOR_DARK_TEXT_PRIMARY,
    COLOR_DARK_TEXT_SECONDARY,
    COLOR_LIGHT_BG_CANVAS,
    COLOR_LIGHT_BORDER_GRID,
    COLOR_LIGHT_BRAND_PRIMARY,
    COLOR_LIGHT_HEADER_BG,
    COLOR_LIGHT_ROW_SELECTED,
    COLOR_LIGHT_SURFACE,
    COLOR_LIGHT_TEXT_PRIMARY,
    COLOR_LIGHT_TEXT_SECONDARY,
)

logger = logging.getLogger(__name__)
_THEME_SAVE_LOCK = threading.RLock()

DEFAULT_CONFIG_PATH = Path("config/settings.json")
FALLBACK_CONFIG_PATH = Path.home() / ".ssbom" / "config.json"


class ThemeManager(QObject):
    """Centralized Theme and Icon Manager with Qt6 Hot-Reload support."""

    theme_changed = pyqtSignal(str)

    def __init__(self, config_path: Path | str | None = None, apply_stylesheet: bool = False) -> None:
        super().__init__()
        if config_path is not None:
            self._config_path = Path(config_path)
        elif FALLBACK_CONFIG_PATH.exists():
            self._config_path = FALLBACK_CONFIG_PATH
        else:
            self._config_path = DEFAULT_CONFIG_PATH

        self._styles_dir = Path(__file__).resolve().parent
        self._icons_dir = self._styles_dir.parent / "assets" / "icons"
        if not self._icons_dir.exists() and hasattr(sys, "_MEIPASS"):
            meipass_icons = Path(getattr(sys, "_MEIPASS")) / "src" / "gui" / "assets" / "icons"
            if meipass_icons.exists():
                self._icons_dir = meipass_icons
        if not self._styles_dir.exists() and hasattr(sys, "_MEIPASS"):
            meipass_styles = Path(getattr(sys, "_MEIPASS")) / "src" / "gui" / "styles"
            if meipass_styles.exists():
                self._styles_dir = meipass_styles

        self._current_theme: str = "light"
        self._effective_theme: str = "light"
        self._icon_cache: dict[tuple[str, str, int, int], QIcon] = {}

        # Load saved theme preference
        saved = self.load_saved_theme()
        self.set_theme(saved, save_preference=False, apply_stylesheet=apply_stylesheet)

    @property
    def icons_dir(self) -> Path:
        """Directory where SVG icons reside."""
        return self._icons_dir

    @property
    def current_theme(self) -> str:
        """Get current user-selected theme setting ('light', 'dark', or 'system')."""
        return self._current_theme

    @property
    def effective_theme(self) -> str:
        """Get effective resolved theme applied ('light' or 'dark')."""
        return self._effective_theme

    def get_current_theme(self) -> str:
        """Get current user-selected theme setting ('light', 'dark', or 'system')."""
        return self._current_theme

    def get_effective_theme(self) -> str:
        """Get effective resolved theme applied ('light' or 'dark')."""
        return self._effective_theme

    def is_dark(self) -> bool:
        """Return True if currently active effective theme is dark."""
        return self._effective_theme == "dark"

    @staticmethod
    def detect_system_theme() -> str:
        """Detect whether host OS is in Dark or Light mode.

        On Windows, queries the 'AppsUseLightTheme' registry key.
        Defaults to 'light' on error or non-Windows platforms.
        """
        if sys.platform == "win32":
            try:
                import winreg

                key_path = r"Software\Microsoft\Windows\CurrentVersion\Themes\Personalize"
                with winreg.OpenKey(winreg.HKEY_CURRENT_USER, key_path) as key:
                    value, _ = winreg.QueryValueEx(key, "AppsUseLightTheme")
                    return "light" if value != 0 else "dark"
            except Exception as e:
                logger.debug(f"Could not read Windows theme registry: {e}")
        return "light"

    def load_saved_theme(self) -> str:
        """Load saved theme preference from config file, defaulting to 'light'."""
        if self._config_path.exists():
            try:
                data = json.loads(self._config_path.read_text(encoding="utf-8"))
                if isinstance(data, dict) and "theme" in data:
                    theme = data["theme"].strip().lower()
                    if theme in ("light", "dark", "system"):
                        return theme
            except Exception as e:
                logger.warning(f"Failed to read theme config from {self._config_path}: {e}")
        return "light"

    def save_theme(self, theme_name: str) -> None:
        """Persist theme preference to config file atomically while preserving other config keys."""
        with _THEME_SAVE_LOCK:
            tmp_path: Path | None = None
            try:
                self._config_path.parent.mkdir(parents=True, exist_ok=True)
                existing: dict[str, Any] = {}
                if self._config_path.exists():
                    try:
                        existing = json.loads(self._config_path.read_text(encoding="utf-8"))
                        if not isinstance(existing, dict):
                            existing = {}
                    except Exception:
                        existing = {}

                existing["theme"] = theme_name
                payload = json.dumps(existing, indent=2, ensure_ascii=False)
                tmp_path = self._config_path.with_name(
                    f"{self._config_path.name}.{os.getpid()}.{threading.get_ident()}.tmp"
                )
                tmp_path.write_text(payload, encoding="utf-8")
                os.replace(tmp_path, self._config_path)
                tmp_path = None
            except Exception as e:
                logger.warning(f"Failed to save theme setting to {self._config_path}: {e}")
            finally:
                if tmp_path is not None:
                    try:
                        tmp_path.unlink(missing_ok=True)
                    except OSError:
                        pass

    def get_stylesheet(self, theme_name: str | None = None) -> str:
        """Get stylesheet content for given theme ('light' or 'dark').

        If not specified, uses the current effective theme.
        """
        target = theme_name or self._effective_theme
        if target == "system":
            target = self.detect_system_theme()

        file_name = "dark_theme.qss" if target == "dark" else "light_theme.qss"
        qss_path = self._styles_dir / file_name
        if qss_path.exists():
            qss = qss_path.read_text(encoding="utf-8")
            icons_posix = self._icons_dir.resolve().as_posix()
            qss = qss.replace('url("src/gui/assets/icons/', f'url("{icons_posix}/')
            qss = qss.replace("url(src/gui/assets/icons/", f"url({icons_posix}/")
            return qss
        logger.error(f"QSS stylesheet file not found: {qss_path}")
        return ""

    @staticmethod
    def build_palette(theme_name: str) -> QPalette:
        """Build an explicit QPalette matching the effective theme ('light' or 'dark').

        Prevents Windows OS Dark Mode from bleeding dark native backgrounds (#1e1e1e / #333333)
        into QScrollArea viewports, QDateEdit, QSpinBox, QListWidget, or QCalendarWidget when
        the application is running in Light Mode (and vice-versa).
        """
        is_dark = theme_name == "dark"
        win_bg = QColor(COLOR_DARK_BG_CANVAS if is_dark else COLOR_LIGHT_BG_CANVAS)
        base_bg = QColor(COLOR_DARK_SURFACE if is_dark else COLOR_LIGHT_SURFACE)
        alt_bg = QColor(COLOR_DARK_HEADER_BG if is_dark else COLOR_LIGHT_HEADER_BG)
        text_fg = QColor(COLOR_DARK_TEXT_PRIMARY if is_dark else COLOR_LIGHT_TEXT_PRIMARY)
        muted_fg = QColor("#64748B" if is_dark else "#94A3B8")
        placeholder_fg = QColor(COLOR_DARK_TEXT_SECONDARY if is_dark else COLOR_LIGHT_TEXT_SECONDARY)
        btn_bg = QColor("#1E293B" if is_dark else COLOR_LIGHT_SURFACE)
        highlight_bg = QColor(COLOR_DARK_ROW_SELECTED if is_dark else COLOR_LIGHT_ROW_SELECTED)
        highlight_fg = QColor(COLOR_DARK_TEXT_PRIMARY if is_dark else COLOR_LIGHT_TEXT_PRIMARY)
        accent_col = QColor(COLOR_DARK_BRAND_PRIMARY if is_dark else COLOR_LIGHT_BRAND_PRIMARY)
        border_col = QColor(COLOR_DARK_BORDER_GRID if is_dark else COLOR_LIGHT_BORDER_GRID)

        palette = QPalette()
        for group in (QPalette.ColorGroup.Active, QPalette.ColorGroup.Inactive):
            palette.setColor(group, QPalette.ColorRole.Window, win_bg)
            palette.setColor(group, QPalette.ColorRole.WindowText, text_fg)
            palette.setColor(group, QPalette.ColorRole.Base, base_bg)
            palette.setColor(group, QPalette.ColorRole.AlternateBase, alt_bg)
            palette.setColor(group, QPalette.ColorRole.ToolTipBase, base_bg)
            palette.setColor(group, QPalette.ColorRole.ToolTipText, text_fg)
            palette.setColor(group, QPalette.ColorRole.PlaceholderText, placeholder_fg)
            palette.setColor(group, QPalette.ColorRole.Text, text_fg)
            palette.setColor(group, QPalette.ColorRole.Button, btn_bg)
            palette.setColor(group, QPalette.ColorRole.ButtonText, text_fg)
            palette.setColor(group, QPalette.ColorRole.BrightText, QColor("#FFFFFF"))
            palette.setColor(group, QPalette.ColorRole.Light, base_bg)
            palette.setColor(group, QPalette.ColorRole.Midlight, alt_bg)
            palette.setColor(group, QPalette.ColorRole.Mid, border_col)
            palette.setColor(group, QPalette.ColorRole.Dark, border_col)
            palette.setColor(group, QPalette.ColorRole.Shadow, QColor("#000000"))
            palette.setColor(group, QPalette.ColorRole.Highlight, highlight_bg)
            palette.setColor(group, QPalette.ColorRole.HighlightedText, highlight_fg)
            palette.setColor(group, QPalette.ColorRole.Link, accent_col)
            palette.setColor(group, QPalette.ColorRole.LinkVisited, accent_col)

        disabled_bg = QColor("#111722" if is_dark else "#F1F5F9")
        palette.setColor(QPalette.ColorGroup.Disabled, QPalette.ColorRole.Window, win_bg)
        palette.setColor(QPalette.ColorGroup.Disabled, QPalette.ColorRole.WindowText, muted_fg)
        palette.setColor(QPalette.ColorGroup.Disabled, QPalette.ColorRole.Base, disabled_bg)
        palette.setColor(QPalette.ColorGroup.Disabled, QPalette.ColorRole.AlternateBase, disabled_bg)
        palette.setColor(QPalette.ColorGroup.Disabled, QPalette.ColorRole.Text, muted_fg)
        palette.setColor(QPalette.ColorGroup.Disabled, QPalette.ColorRole.Button, disabled_bg)
        palette.setColor(QPalette.ColorGroup.Disabled, QPalette.ColorRole.ButtonText, muted_fg)
        palette.setColor(QPalette.ColorGroup.Disabled, QPalette.ColorRole.PlaceholderText, muted_fg)
        palette.setColor(QPalette.ColorGroup.Disabled, QPalette.ColorRole.Highlight, highlight_bg)
        palette.setColor(QPalette.ColorGroup.Disabled, QPalette.ColorRole.HighlightedText, muted_fg)
        return palette

    def _sync_app_palette_and_scheme(self, app: QApplication) -> None:
        """Synchronize Qt6 QStyleHints colorScheme and QPalette with effective theme."""
        try:
            hints = app.styleHints()
            if hints is not None and hasattr(hints, "setColorScheme") and hasattr(Qt, "ColorScheme"):
                scheme = Qt.ColorScheme.Dark if self._effective_theme == "dark" else Qt.ColorScheme.Light
                hints.setColorScheme(scheme)
        except Exception as e:
            logger.debug(f"Could not set Qt ColorScheme hint: {e}")

        try:
            app.setPalette(self.build_palette(self._effective_theme))
        except Exception as e:
            logger.debug(f"Could not set QApplication palette: {e}")

    def set_theme(
        self,
        theme_name: str,
        save_preference: bool = True,
        apply_stylesheet: bool = True,
    ) -> None:
        """Set theme, hot-reload active QApplication stylesheet, and emit signal.

        Args:
            theme_name: 'light', 'dark', or 'system'
            save_preference: If True, writes setting to config file
            apply_stylesheet: If True, applies stylesheet to active QApplication
        """
        theme_clean = theme_name.strip().lower()
        if theme_clean not in ("light", "dark", "system"):
            raise ValueError(f"Unknown theme '{theme_name}'. Expected 'light', 'dark', or 'system'.")

        self._current_theme = theme_clean
        if theme_clean == "system":
            self._effective_theme = self.detect_system_theme()
        else:
            self._effective_theme = theme_clean

        if save_preference:
            self.save_theme(self._current_theme)

        # Apply to running QApplication only if requested
        if apply_stylesheet:
            app = QApplication.instance()
            if app is not None and isinstance(app, QApplication):
                self._sync_app_palette_and_scheme(app)
                qss = self.get_stylesheet(self._effective_theme)
                if app.styleSheet() != qss:
                    app.setStyleSheet(qss)

        self.theme_changed.emit(self._effective_theme)
        logger.debug("Activated theme: %s (effective: %s)", self._current_theme, self._effective_theme)

    def apply_theme_to_app(self) -> None:
        """Apply the current effective palette, color scheme, and stylesheet to active QApplication."""
        app = QApplication.instance()
        if app is not None and isinstance(app, QApplication):
            self._sync_app_palette_and_scheme(app)
            qss = self.get_stylesheet(self._effective_theme)
            if app.styleSheet() != qss:
                app.setStyleSheet(qss)

    def get_icon_path(self, icon_name: str) -> Path:
        """Return Path to an SVG icon by base name."""
        name = icon_name if icon_name.endswith(".svg") else f"{icon_name}.svg"
        return self._icons_dir / name

    def get_styled_icon(
        self,
        icon_name: str,
        color: str | None = None,
        size: QSize | None = None,
    ) -> QIcon:
        """Load and tint an SVG icon with the specified or theme-appropriate color.

        Args:
            icon_name: Base name of SVG icon (e.g. 'download' or 'download.svg')
            color: Hex color string to tint (e.g. '#2563EB'). Defaults to theme's primary text.
            size: Target QSize for rendering (defaults to 24x24).

        Returns:
            QIcon rendered with the requested tint, or empty QIcon on missing file.
        """
        target_color = color or (COLOR_DARK_TEXT_PRIMARY if self.is_dark() else COLOR_LIGHT_TEXT_PRIMARY)
        if isinstance(size, int):
            target_size = QSize(size, size)
        else:
            target_size = size or QSize(24, 24)

        cache_key = (icon_name, target_color.lower(), target_size.width(), target_size.height())
        cached = self._icon_cache.get(cache_key)
        if cached is not None:
            return cached

        svg_path = self.get_icon_path(icon_name)
        if not svg_path.exists():
            logger.warning(f"SVG icon not found: {svg_path}")
            return QIcon()

        try:
            svg_content = svg_path.read_text(encoding="utf-8")
            # Replace currentColor with requested tint color
            tinted = svg_content.replace("currentColor", target_color)

            renderer = QSvgRenderer(QByteArray(tinted.encode("utf-8")))
            if not renderer.isValid():
                return QIcon(str(svg_path))

            pixmap = QPixmap(target_size)
            pixmap.fill(Qt.GlobalColor.transparent)

            painter = QPainter(pixmap)
            renderer.render(painter)
            painter.end()

            icon = QIcon(pixmap)
            if len(self._icon_cache) >= 512:
                self._icon_cache.clear()
            self._icon_cache[cache_key] = icon
            return icon
        except Exception as e:
            logger.warning(f"Failed to render styled icon '{icon_name}': {e}")
            return QIcon(str(svg_path))


_global_theme_manager: ThemeManager | None = None


def get_theme_manager(
    config_path: Path | str | None = None,
    apply_stylesheet: bool = False,
) -> ThemeManager:
    """Retrieve or create singleton ThemeManager instance."""
    global _global_theme_manager
    if _global_theme_manager is not None:
        try:
            _ = _global_theme_manager.objectName()
        except RuntimeError:
            _global_theme_manager = None
    if _global_theme_manager is None:
        _global_theme_manager = ThemeManager(config_path=config_path, apply_stylesheet=apply_stylesheet)
    elif config_path is not None and _global_theme_manager._config_path != Path(config_path):
        _global_theme_manager = ThemeManager(config_path=config_path, apply_stylesheet=apply_stylesheet)
    return _global_theme_manager


def reset_theme_manager() -> None:
    """Reset global ThemeManager instance (useful for test isolation)."""
    global _global_theme_manager
    _global_theme_manager = None
