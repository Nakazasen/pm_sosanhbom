"""Unified Automated BOM Download Dialog for Siemens Teamcenter TC24 & SAP R3.

Designed specifically for non-tech manufacturing engineers and team leads:
- Simple 3-step workflow (Paste BOM list -> Click download).
- Clear separation: Effective date applies ONLY to SAP R3; TC24 PLM always pulls latest.
- Optional intuitive per-BOM date configuration table (only displayed when requested).
"""

from __future__ import annotations

import json
import logging
import os
import re
import shutil
import time
import zipfile
from dataclasses import dataclass
from datetime import date, datetime
from pathlib import Path
from typing import Any, Dict, List, Optional

from src.services.bom_workspace_router import (
    BOMRouteAction,
    BOMSyncSummary,
    BOMWorkspaceRouter,
    pick_latest_file,
)
from src.services.machine_dict_service import MachineDictService, get_machine_dict_service

from PyQt6.QtCore import QDate, QObject, QSize, QThread, QTimer, Qt, pyqtSignal, pyqtSlot
from PyQt6.QtGui import QColor, QFont, QGuiApplication, QTextCursor
from PyQt6.QtWidgets import (
    QButtonGroup,
    QCheckBox,
    QComboBox,
    QDateEdit,
    QDialog,
    QFileDialog,
    QFormLayout,
    QFrame,
    QGroupBox,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QMessageBox,
    QPlainTextEdit,
    QProgressBar,
    QPushButton,
    QRadioButton,
    QScrollArea,
    QTableWidget,
    QTableWidgetItem,
    QTabWidget,
    QTextEdit,
    QVBoxLayout,
    QWidget,
)

from src.automation.tc2412.standardizer import (
    InvalidPLMExportColumnsError,
    inspect_raw_plm_excel_diagnostics,
    is_valid_raw_plm_excel,
    standardize_plm_file,
)
from src.gui.styles import (
    apply_smart_dialog_geometry,
    auto_fit_table_columns,
    ensure_window_fits_screen,
    get_theme_manager,
    setup_interactive_table,
)
from src.ui.i18n import (
    format_date,
    get_date_display_format,
    get_i18n,
    sanitize_error_for_user,
    t,
)

logger = logging.getLogger(__name__)

DEFAULT_CONFIG_PATH = Path("config/settings.json")
FALLBACK_CONFIG_PATH = Path.home() / ".ssbom" / "config.json"
_REPO_SETTINGS_FILE = (Path(__file__).resolve().parents[2] / "config" / "settings.json").resolve()

SO_SANH_BASE_DIR = Path(
    r"\\fstvn01\Data\10_Production Engineering Department(製造技術部)\02.製造技術課\PE Dept\4A. QUAN LY BOM-TDTK-BOM管理-設計変更\SO SANH PLM-CTTT-R3"
)
VIRGO_DIR = SO_SANH_BASE_DIR / "Virgo2"

MODE_BOTH = "BOTH"
MODE_PLM = "PLM"
MODE_SAP = "SAP"


def normalize_model_key(model_name: str | None) -> str:
    """Normalize model string by removing all whitespace and uppercasing."""
    if not model_name:
        return ""
    return "".join(model_name.split()).upper()


def get_persisted_download_dir(
    model_name: str | None = None,
    fallback_dir: Path | None = None,
    config_path: Path | None = None,
) -> Path:
    """Retrieve persisted download directory for a model from settings.json.

    Checks per-model saved directory first (paths.last_download_dirs_by_model),
    then falls back to paths.last_download_dir.
    Verifies that the candidate directory exists and is a directory. If not accessible
    (e.g., offline LAN share, deleted directory), gracefully returns fallback_dir.
    """
    default_fallback = Path(fallback_dir or VIRGO_DIR)
    target_config = config_path or (
        DEFAULT_CONFIG_PATH if DEFAULT_CONFIG_PATH.exists() else FALLBACK_CONFIG_PATH
    )
    if not target_config.exists():
        return default_fallback

    try:
        with open(target_config, "r", encoding="utf-8") as fp:
            data = json.load(fp)
    except Exception as exc:
        logger.warning("Could not read settings for download dir: %s", exc)
        return default_fallback

    paths_sec = data.get("paths", {})
    if not isinstance(paths_sec, dict):
        return default_fallback

    cand_str: Optional[str] = None

    # 1. Check per-model configuration
    if model_name:
        clean_target = "".join(model_name.split())
        norm_target = normalize_model_key(model_name)
        model_dirs = paths_sec.get("last_download_dirs_by_model", {})
        if isinstance(model_dirs, dict):
            if clean_target in model_dirs:
                cand_str = model_dirs[clean_target]
            elif model_name in model_dirs:
                cand_str = model_dirs[model_name]
            else:
                for k, v in model_dirs.items():
                    if normalize_model_key(k) == norm_target:
                        cand_str = v
                        break

    # 2. Check global last_download_dir fallback if no model match
    if not cand_str:
        global_last = paths_sec.get("last_download_dir")
        if isinstance(global_last, str) and global_last.strip():
            cand_str = global_last.strip()

    if cand_str:
        cand_p = Path(cand_str)
        try:
            if cand_p.exists() and cand_p.is_dir():
                return cand_p
            else:
                logger.info(
                    "Persisted directory %s is not accessible, using fallback %s",
                    cand_p,
                    default_fallback,
                )
        except Exception:
            pass

    return default_fallback


def save_persisted_download_dir(
    model_name: str | None,
    dest_dir: Path,
    config_path: Path | None = None,
) -> None:
    """Save the chosen download directory to settings.json atomically.

    Saves under both paths.last_download_dirs_by_model[clean_model] and paths.last_download_dir.
    Preserves all other configuration keys in settings.json.
    """
    target_config = config_path or (
        DEFAULT_CONFIG_PATH if DEFAULT_CONFIG_PATH.exists() else FALLBACK_CONFIG_PATH
    )
    if "PYTEST_CURRENT_TEST" in os.environ:
        try:
            if target_config.resolve() == _REPO_SETTINGS_FILE:
                return
        except OSError:
            pass
    data: dict = {}
    if target_config.exists():
        try:
            with open(target_config, "r", encoding="utf-8") as fp:
                data = json.load(fp)
        except Exception as exc:
            logger.warning("Could not read settings for updating download dir: %s", exc)
            data = {}

    if not isinstance(data, dict):
        data = {}

    if "paths" not in data or not isinstance(data["paths"], dict):
        data["paths"] = {}

    paths_sec = data["paths"]
    dest_str = str(dest_dir).strip()
    paths_sec["last_download_dir"] = dest_str

    if model_name:
        clean_model = "".join(model_name.split())
        if clean_model and not clean_model.startswith("--"):
            if "last_download_dirs_by_model" not in paths_sec or not isinstance(
                paths_sec["last_download_dirs_by_model"], dict
            ):
                paths_sec["last_download_dirs_by_model"] = {}
            paths_sec["last_download_dirs_by_model"][clean_model] = dest_str

    try:
        target_config.parent.mkdir(parents=True, exist_ok=True)
        tmp_file = target_config.with_suffix(".tmp")
        with open(tmp_file, "w", encoding="utf-8") as fp:
            json.dump(data, fp, indent=2, ensure_ascii=False)
        tmp_file.replace(target_config)
        logger.info("Saved persisted download directory %s for model %s", dest_str, model_name)
    except Exception as exc:
        logger.error("Failed to persist download dir to %s: %s", target_config, exc)


def is_bom_scan_suggestion_enabled(config_path: Path | None = None) -> bool:
    """Check if the smart suggestion banner should be shown when opening download dialog."""
    target_config = config_path or (
        DEFAULT_CONFIG_PATH if DEFAULT_CONFIG_PATH.exists() else FALLBACK_CONFIG_PATH
    )
    if not target_config.exists():
        return True
    try:
        with open(target_config, "r", encoding="utf-8") as fp:
            data = json.load(fp)
        return bool(data.get("paths", {}).get("show_bom_scan_suggestion", True))
    except Exception:
        return True


def set_bom_scan_suggestion_enabled(enabled: bool, config_path: Path | None = None) -> None:
    """Save user preference for showing the smart suggestion banner."""
    target_config = config_path or (
        DEFAULT_CONFIG_PATH if DEFAULT_CONFIG_PATH.exists() else FALLBACK_CONFIG_PATH
    )
    if "PYTEST_CURRENT_TEST" in os.environ:
        try:
            if target_config.resolve() == _REPO_SETTINGS_FILE:
                return
        except OSError:
            pass
    data: dict = {}
    if target_config.exists():
        try:
            with open(target_config, "r", encoding="utf-8") as fp:
                data = json.load(fp)
        except Exception:
            data = {}
    if not isinstance(data, dict):
        data = {}
    if "paths" not in data or not isinstance(data["paths"], dict):
        data["paths"] = {}
    data["paths"]["show_bom_scan_suggestion"] = enabled
    try:
        target_config.parent.mkdir(parents=True, exist_ok=True)
        tmp_file = target_config.with_suffix(".tmp")
        with open(tmp_file, "w", encoding="utf-8") as fp:
            json.dump(data, fp, indent=2, ensure_ascii=False)
        tmp_file.replace(target_config)
    except Exception as exc:
        logger.error("Failed to save show_bom_scan_suggestion to %s: %s", target_config, exc)


def try_parse_date(date_str: str) -> Optional[date]:
    """Attempt to parse date string across common factory spreadsheet formats."""
    clean = date_str.strip().strip(",;|\t/.-")
    formats = [
        "%Y/%m/%d",
        "%Y-%m-%d",
        "%d/%m/%Y",
        "%d.%m.%Y",
        "%d-%m-%Y",
        "%Y%m%d",
        "%Y.%m.%d",
    ]
    for fmt in formats:
        try:
            return datetime.strptime(clean, fmt).date()
        except ValueError:
            continue
    return None


def convert_to_pure_xlsx(src_file: Path, dest_xlsx: Path) -> bool:
    """Lossless conversion from TC2412 export to pure .xlsx, preserving 100% of formatting."""
    try:
        with zipfile.ZipFile(src_file, "r") as zin:
            with zipfile.ZipFile(dest_xlsx, "w", compression=zipfile.ZIP_DEFLATED) as zout:
                for item in zin.infolist():
                    if item.filename.endswith("vbaProject.bin"):
                        continue
                    data = zin.read(item.filename)
                    if item.filename == "[Content_Types].xml":
                        data = data.replace(
                            b"application/vnd.ms-excel.sheet.macroEnabled.main+xml",
                            b"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml",
                        )
                    zout.writestr(item, data)
        return True
    except Exception as exc:
        logger.warning("Error converting to pure xlsx: %s", exc)
        return False


def is_macro_file(file_path: Path) -> bool:
    """Check if an Excel file contains macro parts (.xlsm, .xltm or internal vbaProject/macroEnabled)."""
    if not file_path.exists():
        return False
    if file_path.suffix.lower() in (".xlsm", ".xltm") or "macro" in file_path.name.lower():
        return True
    try:
        with zipfile.ZipFile(file_path, "r") as z:
            names = set(z.namelist())
            if any("vbaProject" in n for n in names):
                return True
            if "[Content_Types].xml" in names:
                ct = z.read("[Content_Types].xml").decode("utf-8", errors="ignore")
                if "macroEnabled" in ct:
                    return True
    except Exception:
        pass
    return False


def ensure_ktct_trong_arrangement(driver, panel, wait) -> bool:
    """Ensure that Template is 'Custom' and 'KTCT_Trong' column arrangement is selected.

    Directly implements Slide 6 (BOM-EXPORT-CONFIG-01) from tai_lieu_huong_dan_download_BOM.pptx:
    - Step 10: Select Template -> 'Custom'
    - Step 11: Click Column Arrangement button -> Select 'KTCT_Trong'
    """
    try:
        from selenium.webdriver.common.by import By
        from selenium.webdriver.common.keys import Keys

        # 1. Step 10: Ensure Template is 'Custom'
        try:
            tmpl_inputs = panel.find_elements(
                By.CSS_SELECTOR,
                "input[aria-label*='Template'], input[placeholder*='Template']"
            )
            if not tmpl_inputs:
                tmpl_inputs = driver.find_elements(
                    By.CSS_SELECTOR,
                    "form.sw-command-panel input[aria-label*='Template'], input[aria-label*='Template']"
                )
            if not tmpl_inputs:
                tmpl_inputs = panel.find_elements(
                    By.XPATH,
                    ".//*[contains(text(),'Template')]/following::input[1]"
                )

            if tmpl_inputs:
                tmpl_input = tmpl_inputs[0]
                curr_val = (tmpl_input.get_attribute("value") or "").strip()
                if "Custom" not in curr_val:
                    driver.execute_script("arguments[0].scrollIntoView(true);", tmpl_input)
                    tmpl_input.click()
                    time.sleep(0.5)
                    tmpl_input.send_keys(Keys.CONTROL + "a")
                    tmpl_input.send_keys(Keys.BACKSPACE)
                    tmpl_input.send_keys("Custom")
                    time.sleep(1)

                    custom_opts = driver.find_elements(
                        By.XPATH,
                        "//div[contains(@class,'sw-lov')]//li[normalize-space()='Custom' or contains(.,'Custom')]"
                        " | //div[contains(@class,'aw-popup')]//li[normalize-space()='Custom' or contains(.,'Custom')]"
                        " | //div[contains(@class,'sw-popup')]//li[normalize-space()='Custom' or contains(.,'Custom')]"
                        " | //li[normalize-space()='Custom']"
                    )
                    if custom_opts:
                        try:
                            custom_opts[0].click()
                        except Exception:
                            driver.execute_script("arguments[0].click();", custom_opts[0])
                    else:
                        tmpl_input.send_keys(Keys.ENTER)
                    time.sleep(2)
        except Exception as t_err:
            logger.debug("Template selection error: %s", t_err)

        # Check if KTCT_Trong is already active in panel
        panel_text = getattr(panel, "text", "")
        if "KTCT_Trong" in panel_text:
            return True

        # 2. Step 11: Click Column Arrangement icon and select KTCT_Trong
        arr_btn = None
        for _ in range(5):
            arr_btns = panel.find_elements(By.CSS_SELECTOR, "button[command-id='Arm0ArrangeViewConfigs']")
            if not arr_btns:
                arr_btns = driver.find_elements(By.CSS_SELECTOR, "button[command-id='Arm0ArrangeViewConfigs']")
            if not arr_btns:
                arr_btns = panel.find_elements(
                    By.XPATH,
                    ".//*[contains(text(),'Arrangement')]/following::button[1]"
                    " | .//button[contains(@title,'Column') or contains(@aria-label,'Column') or contains(@command-id,'Arrange')]"
                )
            if arr_btns:
                arr_btn = arr_btns[0]
                break
            time.sleep(1)

        if arr_btn:
            try:
                arr_btn.click()
            except Exception:
                driver.execute_script("arguments[0].click();", arr_btn)
            time.sleep(2)

            menu_items = driver.find_elements(
                By.CSS_SELECTOR,
                "div.aw-popup div.aw-widgets-cellListItem, div.aw-popup li, div.sw-popup li, div.sw-popup div, div.sw-popupContent li",
            )
            for m in menu_items:
                if (m.text or "").strip() == "KTCT_Trong" or "KTCT_Trong" in (m.text or ""):
                    try:
                        m.click()
                    except Exception:
                        driver.execute_script("arguments[0].click();", m)
                    time.sleep(2)
                    return True
        return False
    except Exception as exc:
        logger.warning("Failed selecting KTCT_Trong arrangement: %s", exc)
        return False


def _minimize_sap_window(session: Any = None) -> None:
    """Minimize SAP GUI main window to prevent focus stealing."""
    if session is not None:
        try:
            wnd0 = session.findById("wnd[0]")
            if hasattr(wnd0, "iconify"):
                wnd0.iconify()
            elif hasattr(wnd0, "Iconify"):
                wnd0.Iconify()
        except Exception:
            pass

    # Windows API minimize non-activating
    try:
        import ctypes
        user32 = ctypes.windll.user32

        def _min_sap_win(hwnd, _):
            length = user32.GetWindowTextLengthW(hwnd)
            if length > 0:
                buf = ctypes.create_unicode_buffer(length + 1)
                user32.GetWindowTextW(hwnd, buf, length + 1)
                class_buf = ctypes.create_unicode_buffer(256)
                user32.GetClassNameW(hwnd, class_buf, 256)
                cls_name = class_buf.value
                val = buf.value

                # Target actual SAP GUI frontend windows, avoiding generic browser tabs or editors
                is_sap_class = cls_name.startswith("SAP_") or cls_name.startswith("Sap")
                is_sap_title = (
                    "SAP Easy Access" in val
                    or "SAP R/3" in val
                    or "SAP GUI" in val
                    or "cs12" in val.lower()
                    or val.startswith("SAP ")
                )
                is_excluded = any(excl in val for excl in ("Chrome", "Edge", "Firefox", "Notepad", "Code"))

                if (is_sap_class or is_sap_title) and not is_excluded:
                    user32.ShowWindow(hwnd, 7)  # SW_SHOWMINNOACTIVE
            return True

        WNDENUMPROC = ctypes.WINFUNCTYPE(ctypes.c_bool, ctypes.c_int, ctypes.c_int)
        user32.EnumWindows(WNDENUMPROC(_min_sap_win), 0)
    except Exception:
        pass


@dataclass
class BOMDownloadItem:
    """Represents a single BOM part number with optional custom valid date for SAP R3."""
    part_number: str
    custom_date: Optional[date] = None

    @property
    def has_custom_date(self) -> bool:
        return self.custom_date is not None


def parse_bom_items(raw_text: str) -> List[BOMDownloadItem]:
    """Parse raw text into structured BOMDownloadItems.
    
    Extracts part numbers and optional dates if user pastes multiple columns from Excel.
    """
    if not raw_text:
        return []

    items: List[BOMDownloadItem] = []
    seen = set()

    for line in raw_text.splitlines():
        line_clean = line.strip()
        if not line_clean:
            continue

        tokens = [t.strip() for t in line_clean.replace("\t", " ").replace(",", " ").replace(";", " ").replace("|", " ").split() if t.strip()]
        if not tokens:
            continue

        part = tokens[0].upper()
        if not part or part in seen:
            continue
        seen.add(part)

        custom_dt = None
        if len(tokens) > 1:
            custom_dt = try_parse_date(tokens[1])

        items.append(BOMDownloadItem(part_number=part, custom_date=custom_dt))

    return items


def parse_part_numbers(raw_text: str) -> List[str]:
    """Backwards compatibility helper returning list of part number strings."""
    return [item.part_number for item in parse_bom_items(raw_text)]


PART_REGEX = re.compile(r"(?:PLM_|R3_)?((?:[0-9]{3}|[A-Z][0-9]{2})[A-Z0-9]{7})", re.IGNORECASE)


@dataclass
class BOMPartStatus:
    """Represents a BOM part and the availability of its PLM and SAP R3 files."""

    part_number: str
    has_plm: bool = False
    plm_path: Optional[Path] = None
    plm_size: int = 0
    plm_mtime: Optional[float] = None
    has_r3: bool = False
    r3_path: Optional[Path] = None
    r3_size: int = 0
    r3_mtime: Optional[float] = None

    @property
    def needs_r3(self) -> bool:
        """True if PLM file exists but SAP R3 file is missing."""
        return self.has_plm and not self.has_r3

    @property
    def needs_plm(self) -> bool:
        """True if SAP R3 file exists but PLM file is missing."""
        return self.has_r3 and not self.has_plm

    @property
    def is_complete(self) -> bool:
        """True if both PLM and SAP R3 files exist."""
        return self.has_plm and self.has_r3

    @property
    def needs_both(self) -> bool:
        """True if neither PLM nor SAP R3 file exists (e.g. newly created engineer machine folder)."""
        return not self.has_plm and not self.has_r3

    @property
    def is_incomplete(self) -> bool:
        """True if missing PLM, R3, or both."""
        return not self.is_complete

    @property
    def status_summary(self) -> str:
        if self.is_complete:
            return t("plm_scan.status_complete")
        elif self.needs_r3:
            return t("plm_scan.status_needs_r3")
        elif self.needs_plm:
            return t("plm_scan.status_needs_plm")
        else:
            return t("plm_scan.status_none")


def extract_part_from_name(name: str) -> Optional[str]:
    """Extract 10-character machine part number from file or directory name."""
    if not name:
        return None
    m = PART_REGEX.search(name)
    if m:
        return m.group(1).upper()
    return None


def scan_bom_directory(
    folder: Path,
    extra_parts: Optional[List[str]] = None,
    extra_roots: Optional[List[Path]] = None,
    known_machine_dirs: Optional[Dict[str, Path]] = None,
) -> List[BOMPartStatus]:
    """Scan directory and multi-level workspace folders, analyzing PLM & R3 status.

    Scans:
    1. Direct files in folder: PLM_<part>.xlsx, R3_<part>.xlsx / .xls (picking newest mtime)
    2. Multi-level <PartCode> folders (including <Stage>/<YYYY.MM>/<PartCode>/) via BOMWorkspaceRouter
    3. Any extra_parts supplied (e.g. from active Project)
    """
    parts_map: Dict[str, BOMPartStatus] = {}

    if extra_parts:
        for p in extra_parts:
            clean_p = p.strip().upper()
            if clean_p and clean_p not in parts_map:
                parts_map[clean_p] = BOMPartStatus(part_number=clean_p)

    def _apply_candidate_file(st: BOMPartStatus, cand: Path, source_kind: str) -> None:
        try:
            sz = cand.stat().st_size
            mtime = cand.stat().st_mtime
        except Exception:
            sz = 0
            mtime = None

        if source_kind == "PLM":
            if not st.has_plm or (mtime is not None and (st.plm_mtime is None or mtime >= st.plm_mtime)):
                st.has_plm = True
                st.plm_path = cand
                st.plm_size = sz
                st.plm_mtime = mtime
        elif source_kind == "R3":
            if not st.has_r3 or (mtime is not None and (st.r3_mtime is None or mtime >= st.r3_mtime)):
                st.has_r3 = True
                st.r3_path = cand
                st.r3_size = sz
                st.r3_mtime = mtime

    # 1. Inspect direct files in folder if accessible
    if folder.exists() and folder.is_dir():
        try:
            entries = list(folder.iterdir())
        except Exception as exc:
            logger.warning("Cannot list directory %s: %s", folder, exc)
            entries = []

        for item in entries:
            if not item.is_file():
                continue
            if item.name.startswith("~$") or item.name.endswith(".tmp") or item.name.endswith(".pure.xlsx"):
                continue
            part = extract_part_from_name(item.name)
            if not part:
                continue
            fname_upper = item.name.upper()
            if fname_upper.startswith("BOM_") or fname_upper.startswith("TONGHOP"):
                continue
            if part not in parts_map:
                parts_map[part] = BOMPartStatus(part_number=part)
            st = parts_map[part]

            if fname_upper.startswith("PLM") or "PLM_" in fname_upper:
                _apply_candidate_file(st, item, "PLM")
            elif fname_upper.startswith("R3") or "R3_" in fname_upper:
                _apply_candidate_file(st, item, "R3")

    # 2. Discover <PartCode> folders across flat and multi-level (<Model>/<Stage>/<YYYY.MM>/<PartCode>) hierarchies
    roots_to_scan: List[Path] = []
    if folder.exists() and folder.is_dir():
        roots_to_scan.append(folder)
    for r in extra_roots or []:
        if r and r not in roots_to_scan and r.exists() and r.is_dir():
            roots_to_scan.append(r)

    discovered_dirs: Dict[str, Path] = {}
    if roots_to_scan:
        try:
            raw_discovered = BOMWorkspaceRouter(max_depth=4).discover_machine_folders(roots_to_scan)
            for d_part, d_paths in raw_discovered.items():
                if isinstance(d_paths, list):
                    if d_paths:
                        discovered_dirs[d_part] = Path(d_paths[0])
                elif d_paths:
                    discovered_dirs[d_part] = Path(d_paths)
        except Exception as exc:
            logger.debug("Router folder discovery skipped in scan_bom_directory: %s", exc)

    if known_machine_dirs:
        for k_part, k_dir in known_machine_dirs.items():
            clean_k = str(k_part).strip().upper()
            if clean_k and k_dir and Path(k_dir).is_dir():
                discovered_dirs[clean_k] = Path(k_dir)

    for part, mdir in discovered_dirs.items():
        if part not in parts_map:
            parts_map[part] = BOMPartStatus(part_number=part)
        st = parts_map[part]
        try:
            plm_cands: List[Path] = []
            r3_cands: List[Path] = []
            for sf in mdir.glob("*.xls*"):
                if not sf.is_file() or sf.name.startswith("~$") or sf.name.endswith(".pure.xlsx"):
                    continue
                sf_upper = sf.name.upper()
                if sf_upper.startswith("BOM_") or sf_upper.startswith("TONGHOP"):
                    continue
                if sf_upper.startswith("PLM") or "PLM_" in sf_upper:
                    plm_cands.append(sf)
                elif sf_upper.startswith("R3") or "R3_" in sf_upper:
                    r3_cands.append(sf)

            best_plm = pick_latest_file(plm_cands)
            if best_plm is not None:
                _apply_candidate_file(st, best_plm, "PLM")
            best_r3 = pick_latest_file(r3_cands)
            if best_r3 is not None:
                _apply_candidate_file(st, best_r3, "R3")
        except Exception:
            pass

    # 3. Fallback targeted check in root folder for any remaining missing files
    if folder.exists() and folder.is_dir():
        for part, st in parts_map.items():
            if not st.has_plm:
                for cand in [folder / f"PLM_{part}.xlsx", folder / f"PLM_{part}.xls"]:
                    if cand.exists():
                        _apply_candidate_file(st, cand, "PLM")
                        break
            if not st.has_r3:
                for cand in [folder / f"R3_{part}.xlsx", folder / f"R3_{part}.xls"]:
                    if cand.exists():
                        _apply_candidate_file(st, cand, "R3")
                        break

    return sorted(parts_map.values(), key=lambda x: x.part_number)


class UnifiedBOMDownloadWorker(QObject):
    """Executes multi-source BOM downloads (TC24 PLM and/or SAP R3 CS12) in background."""

    progress = pyqtSignal(int, str)       # percent (0-100), status message
    log_message = pyqtSignal(str)         # detailed log output
    finished = pyqtSignal(bool, str)      # success boolean, summary string

    def __init__(
        self,
        items: List[BOMDownloadItem],
        mode: str,
        tc_account: str,
        tc_auto_standardize: bool,
        sap_plant: str,
        sap_bom_usage: str,
        sap_alternative: str,
        sap_default_date: date,
        custom_dates_map: Dict[str, date],  # Part -> specific date if enabled
        dest_dir: Path,
        model_name: str = "Virgo",
        sap_auto_logout: bool = True,
        part_model_map: Optional[Dict[str, str]] = None,
        apply_bolocbom: bool = True,
        known_machine_dirs: Optional[Dict[str, Path]] = None,
        extra_workspace_roots: Optional[List[Path]] = None,
        auto_route_workspace: bool = True,
    ) -> None:
        super().__init__()
        self.items = items
        self.mode = mode
        self.tc_account = tc_account
        self.tc_auto_standardize = tc_auto_standardize
        self.sap_plant = sap_plant
        self.sap_bom_usage = sap_bom_usage
        self.sap_alternative = sap_alternative
        self.sap_default_date = sap_default_date
        self.custom_dates_map = custom_dates_map
        self.dest_dir = dest_dir
        self.model_name = model_name
        self.sap_auto_logout = sap_auto_logout
        self.part_model_map = part_model_map or {}
        self.apply_bolocbom = apply_bolocbom
        self.known_machine_dirs = dict(known_machine_dirs or {})
        self.extra_workspace_roots = list(extra_workspace_roots or [])
        self.auto_route_workspace = auto_route_workspace
        self.sync_summary = BOMSyncSummary()
        self._machine_dict = get_machine_dict_service()
        self._active_tc_client: Any = None

    @pyqtSlot()
    def run(self) -> None:
        """Run download and standardization pipeline according to selected mode."""
        total_parts = len(self.items)
        if total_parts == 0:
            self.finished.emit(False, t("plm_download.worker_no_parts"))
            return

        try:
            import pythoncom
            pythoncom.CoInitialize()
        except Exception:
            pass

        try:
            self._execute_run(total_parts)
        finally:
            try:
                import gc
                gc.collect()
            except Exception:
                pass
            try:
                import pythoncom
                pythoncom.CoUninitialize()
            except Exception:
                pass

    def _build_workspace_roots(self) -> List[Path]:
        roots: List[Path] = [self.dest_dir]
        for r in self.extra_workspace_roots:
            if r and r not in roots:
                roots.append(r)
        return roots

    def _format_routed_folder_label(self, target_dir: Path) -> str:
        for base in self._build_workspace_roots():
            try:
                rel = target_dir.resolve().relative_to(base.resolve())
                rel_str = str(rel).replace("\\", "/")
                if rel_str and rel_str != ".":
                    return rel_str
            except Exception:
                continue
        parts = target_dir.parts
        return "/".join(parts[-3:]) if len(parts) >= 3 else target_dir.name

    def _route_downloaded_file(
        self,
        router: BOMWorkspaceRouter,
        file_path: Path,
        part: str,
        source_type: str,
    ) -> Optional[BOMRouteAction]:
        if not self.auto_route_workspace or not file_path.exists():
            return None

        action = router.route_file(
            source_file=file_path,
            known_machine_dirs=self.known_machine_dirs,
            workspace_roots=self._build_workspace_roots(),
            remove_outer_source=True,
            explicit_part_code=part,
            explicit_source_type=source_type,
        )
        self.sync_summary.record(action)

        if action.status in ("routed", "updated", "already_in_place") and action.target_dir is not None:
            folder_label = self._format_routed_folder_label(action.target_dir)
            fname = action.target_file.name if action.target_file else file_path.name
            self.log_message.emit(
                t("plm_download.worker_log_route_placed", folder=folder_label, filename=fname)
            )
            if action.archived_files:
                arch_names = ", ".join(p.name for p in action.archived_files)
                self.log_message.emit(
                    t("plm_download.worker_log_route_archived", folder=folder_label, archived=arch_names)
                )
            if action.needs_bom_inheritance_update and action.existing_bom_output is not None:
                self.log_message.emit(
                    t(
                        "plm_download.worker_log_route_needs_bom_update",
                        part=part,
                        bom_name=action.existing_bom_output.name,
                    )
                )
        elif action.status == "unmatched":
            self.log_message.emit(
                t("plm_download.worker_log_route_unmatched", part=part, filename=file_path.name)
            )
        elif action.status == "error":
            self.log_message.emit(
                t("plm_download.worker_log_route_error", part=part, error=action.message)
            )
        return action

    @staticmethod
    def _is_browser_session_dead(exc: Exception) -> bool:
        cls_name = type(exc).__name__.lower()
        msg_low = str(exc).lower()
        if "invalidsessionid" in cls_name or "webdriverexception" in cls_name:
            if any(
                tok in msg_low or tok in cls_name
                for tok in (
                    "invalidsessionid",
                    "invalid session id",
                    "session deleted",
                    "disconnected",
                    "not reachable",
                    "target window already closed",
                    "browser has closed",
                    "failed to establish a new connection",
                    "connection refused",
                )
            ):
                return True
        return any(
            tok in msg_low
            for tok in (
                "invalid session id",
                "session deleted",
                "target window already closed",
                "browser has closed",
                "chrome not reachable",
                "msedge not reachable",
            )
        )

    def _close_tc_client_safely(self, tc_client: Any = None) -> None:
        target = tc_client if tc_client is not None else self._active_tc_client
        if target is not None:
            try:
                target.close()
            except Exception:
                pass
        if target is self._active_tc_client or tc_client is None:
            self._active_tc_client = None

    def _ensure_tc_client(
        self,
        tc_client: Any,
        download_scratch: Path,
        tc_user: str,
        tc_pass: str,
        part: str,
    ) -> Any:
        from src.automation.tc2412.client import TC2412AutomationClient
        from src.automation.tc2412.session import BrowserConfig, TC2412SessionManager

        candidate = tc_client if tc_client is not None else self._active_tc_client
        if candidate is not None:
            try:
                _ = candidate.driver.current_url
                self._active_tc_client = candidate
                return candidate
            except Exception:
                self._close_tc_client_safely(candidate)
                candidate = None

        self.log_message.emit(t("plm_download.worker_log_tc_init_browser", part=part))
        config = BrowserConfig(
            download_dir=download_scratch,
            headless=True,
        )
        sm = TC2412SessionManager(config=config)
        new_client = TC2412AutomationClient(session_manager=sm)

        self.log_message.emit(t("plm_download.worker_log_tc_login_start", user=tc_user))
        try:
            new_client.login(username=tc_user, password=tc_pass)
            self.log_message.emit(t("plm_download.worker_log_tc_login_ok"))
        except Exception as login_err:
            self.log_message.emit(
                t("plm_download.worker_log_tc_login_failed", user=tc_user, error=login_err)
            )
            self._close_tc_client_safely(new_client)
            raise RuntimeError(f"Teamcenter login failed for {tc_user}: {login_err}") from login_err

        self._active_tc_client = new_client
        return new_client

    def _process_single_tc_part(
        self,
        part: str,
        tc_client: Any,
        download_scratch: Path,
        tc_user: str,
        tc_pass: str,
        workspace_router: BOMWorkspaceRouter,
    ) -> Any:
        from selenium.common.exceptions import NoSuchElementException, StaleElementReferenceException
        from selenium.webdriver.common.by import By
        from selenium.webdriver.support import expected_conditions as EC
        from selenium.webdriver.support.ui import WebDriverWait

        from src.automation.tc2412.client import safe_trigger_export_to_excel

        part_model = self.part_model_map.get(part)
        if not part_model:
            info = self._machine_dict.extract_and_lookup_material(part)
            if info and info.machine_name:
                part_model = info.machine_name
            else:
                part_model = self.model_name or "raw"

        model_slug = re.sub(r"[^\w]+", "_", part_model.strip().lower()).strip("_")
        bak_dir_name = f"backup_before_{model_slug}_filter"
        bak_dir = self.dest_dir / bak_dir_name

        raw_file = None
        if bak_dir.exists() and (bak_dir / f"PLM_{part}.xlsx").exists():
            raw_file = bak_dir / f"PLM_{part}.xlsx"
        else:
            for other_bak in self.dest_dir.glob("backup_before_*_filter"):
                cand = other_bak / f"PLM_{part}.xlsx"
                if cand.exists():
                    raw_file = cand
                    break

        # Strictly validate cached backup (including mandatory Parts Text / KTCT_Trong columns)
        if raw_file and raw_file.exists():
            if not is_valid_raw_plm_excel(raw_file):
                self.log_message.emit(
                    t("plm_download.worker_log_tc_invalid_backup", name=raw_file.name)
                )
                raw_file = None

        target_dest = self.dest_dir / f"PLM_{part}.xlsx"
        part_scratch: Optional[Path] = None

        try:
            if raw_file and raw_file.exists():
                self.log_message.emit(
                    t("plm_download.worker_log_tc_found_backup", name=raw_file.name)
                )
                orig_c, final_c = standardize_plm_file(
                    raw_file,
                    target_dest,
                    prune_electrical=self.tc_auto_standardize,
                    validate_item_names=True,
                )
                self.log_message.emit(
                    t(
                        "plm_download.worker_log_tc_standardized_backup",
                        orig=f"{orig_c:,}",
                        final=f"{final_c:,}",
                    )
                )
            else:
                part_scratch = download_scratch / f"{part}_{int(time.time() * 1000)}"
                part_scratch.mkdir(parents=True, exist_ok=True)

                tc_client = self._ensure_tc_client(
                    tc_client=tc_client,
                    download_scratch=download_scratch,
                    tc_user=tc_user,
                    tc_pass=tc_pass,
                    part=part,
                )
                driver = tc_client.driver
                wait = WebDriverWait(
                    driver, 25, ignored_exceptions=(NoSuchElementException, StaleElementReferenceException)
                )

                for cdp_cmd in ("Browser.setDownloadBehavior", "Page.setDownloadBehavior"):
                    try:
                        driver.execute_cdp_cmd(
                            cdp_cmd,
                            {"behavior": "allow", "downloadPath": str(part_scratch.resolve())},
                        )
                        break
                    except Exception:
                        continue

                # Ensure any leftover right-hand command panel from a previous item is closed
                try:
                    close_btns = driver.find_elements(
                        By.CSS_SELECTOR,
                        "button[command-id='Awp0ClosePanel'], button.aw-commands-close",
                    )
                    for cb in close_btns:
                        if cb.is_displayed():
                            driver.execute_script("arguments[0].click();", cb)
                            time.sleep(0.3)
                except Exception:
                    pass

                # 1. Search item (allow up to 45s for heavy BOM queries)
                self.log_message.emit(t("plm_download.worker_log_tc_search", part=part))
                tc_client.search_item(part, timeout=45)
                time.sleep(2.5)

                # 2. Content tab: Actively locate and click the Content tab element
                self.log_message.emit(t("plm_download.worker_log_tc_content_tab"))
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
                        time.sleep(3)
                        exp_test = driver.find_elements(
                            By.CSS_SELECTOR,
                            "button[button-id='Awb0Expand'], button.aw-commandId-Awb0Expand, button[command-id='Awb0Expand']",
                        )
                        if exp_test and any(b.is_displayed() for b in exp_test):
                            break
                    time.sleep(1)

                # 3. Expand Below
                exp_btn = wait.until(
                    EC.element_to_be_clickable(
                        (
                            By.CSS_SELECTOR,
                            "button[button-id='Awb0Expand'], button.aw-commandId-Awb0Expand, button[command-id='Awb0Expand']",
                        )
                    )
                )
                try:
                    exp_btn.click()
                except Exception:
                    driver.execute_script(
                        "var b = document.querySelector(\"button[button-id='Awb0Expand'], button.aw-commandId-Awb0Expand, [command-id='Awb0Expand']\"); if(b) b.click();"
                    )
                time.sleep(2)

                cmds = wait.until(
                    lambda d: d.find_elements(
                        By.CSS_SELECTOR,
                        "div.aw-widgets-cellListItem, [command-id='Awb0ExpandBelow'], button[button-id='Awb0ExpandBelow'], div.sw-popup div",
                    )
                )
                exp_below = None
                for c in cmds:
                    try:
                        txt = (c.text or "").lower()
                        cid = (c.get_attribute("command-id") or "").lower()
                        bid = (c.get_attribute("button-id") or "").lower()
                        if "expand below" in txt or cid == "awb0expandbelow" or bid == "awb0expandbelow":
                            exp_below = c
                            break
                    except StaleElementReferenceException:
                        pass

                if exp_below:
                    try:
                        exp_below.click()
                    except Exception:
                        driver.execute_script("arguments[0].click();", exp_below)
                    self.log_message.emit(t("plm_download.worker_log_tc_expanding"))
                    time.sleep(15)

                # 5. Open Export to Excel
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
                    driver.execute_script(
                        "var b = document.querySelector(\"button[command-id='Arm0ExportImport'], button[button-id='Arm0ExportImport'], button.aw-commandId-Arm0ExportImport\"); if(b) b.click();"
                    )
                time.sleep(2)

                popup_items = wait.until(
                    lambda d: d.find_elements(
                        By.CSS_SELECTOR, "div.aw-popup-commandListContainer, div.aw-popup, div.sw-popup"
                    )
                )
                target_btn = None
                for popup in popup_items:
                    if popup.is_displayed():
                        for it in popup.find_elements(By.CSS_SELECTOR, ".aw-command, .aw-widgets-cellListItem, button, a, div"):
                            try:
                                txt = (it.text or "").strip().lower()
                                cid = (it.get_attribute("command-id") or "").lower()
                                if "import" in txt or "import" in cid:
                                    continue
                                if "export to excel" in txt or cid == "awp0exporttoexcel":
                                    target_btn = it
                                    break
                            except StaleElementReferenceException:
                                pass
                    if target_btn:
                        break

                if target_btn:
                    try:
                        target_btn.click()
                    except Exception:
                        driver.execute_script("arguments[0].click();", target_btn)
                else:
                    safe_trigger_export_to_excel(driver, timeout=10)
                time.sleep(3)

                # 6. Panel configuration: Fail-Closed KTCT_Trong validation (up to 3 retries)
                panel = None
                has_ktct = False
                for ktct_try in range(1, 4):
                    panel = wait.until(
                        EC.presence_of_element_located(
                            (By.CSS_SELECTOR, "form.sw-command-panel, div.sw-right-dialog form, form")
                        )
                    )
                    has_ktct = ensure_ktct_trong_arrangement(driver, panel, wait)
                    if has_ktct:
                        break
                    logger.warning("KTCT_Trong selection retry %d/3 failed for %s", ktct_try, part)
                    time.sleep(1.5)

                if not has_ktct or panel is None:
                    self.log_message.emit(t("plm_download.worker_log_tc_ktct_failed", part=part))
                    raise InvalidPLMExportColumnsError(
                        t("plm_download.worker_err_tc_ktct_missing", part=part)
                    )
                self.log_message.emit(t("plm_download.worker_log_tc_ktct_ok"))

                # Uncheck background for direct download
                cbs = panel.find_elements(By.CSS_SELECTOR, "input[type='checkbox']")
                for cb in cbs:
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
                                try:
                                    cb.click()
                                except Exception:
                                    driver.execute_script("arguments[0].click();", cb)
                                time.sleep(0.5)
                    except Exception:
                        pass

                # Click Export button
                export_btn = wait.until(
                    EC.element_to_be_clickable(
                        (By.XPATH, "//button[normalize-space()='Export' or @button-id='exportBtn']")
                    )
                )
                export_click_ts = time.time()
                driver.execute_script("arguments[0].click();", export_btn)
                self.log_message.emit(t("plm_download.worker_log_tc_export_waiting"))

                # Wait for download to complete and stabilize (isolated part_scratch + mtime fallback)
                start_dl_wait = time.time()
                downloaded_path = None
                last_size = -1
                stable_count = 0
                while time.time() - start_dl_wait < 90:
                    time.sleep(1.5)
                    cr_files = (
                        list(part_scratch.glob("*.crdownload"))
                        + list(part_scratch.glob("*.tmp"))
                        + list(part_scratch.glob("*.download"))
                        + list(download_scratch.glob("*.crdownload"))
                        + list(download_scratch.glob("*.tmp"))
                        + list(download_scratch.glob("*.download"))
                    )
                    if cr_files:
                        continue

                    cand_files = [
                        f for f in part_scratch.glob("*")
                        if f.is_file()
                        and not f.name.endswith(".crdownload")
                        and not f.name.endswith(".tmp")
                        and not f.name.endswith(".download")
                        and not f.name.endswith(".pure.xlsx")
                    ]
                    if not cand_files:
                        for f in download_scratch.iterdir():
                            if (
                                f.is_file()
                                and not f.name.endswith((".crdownload", ".tmp", ".download", ".pure.xlsx"))
                                and f.stat().st_mtime >= export_click_ts - 1.5
                            ):
                                moved_cand = part_scratch / f.name
                                try:
                                    shutil.move(str(f), str(moved_cand))
                                    cand_files.append(moved_cand)
                                except Exception:
                                    pass
                    if cand_files:
                        cand = cand_files[0]
                        curr_size = cand.stat().st_size
                        if curr_size > 1000:
                            if curr_size == last_size:
                                stable_count += 1
                            else:
                                stable_count = 0
                                last_size = curr_size

                            if stable_count >= 1:
                                try:
                                    if zipfile.is_zipfile(cand):
                                        with open(cand, "rb") as tf:
                                            tf.seek(0)
                                        downloaded_path = cand
                                        break
                                except Exception:
                                    pass

                if not downloaded_path:
                    raise TimeoutError(t("plm_download.worker_err_tc_timeout", part=part))

                if downloaded_path.suffix.lower() not in (".xlsx", ".xlsm", ".xltx", ".xltm"):
                    ext_path = downloaded_path.with_suffix(".xlsx")
                    shutil.move(downloaded_path, ext_path)
                    downloaded_path = ext_path

                clean_xlsx = part_scratch / f"PLM_{part}.pure.xlsx"
                if is_macro_file(downloaded_path):
                    self.log_message.emit(t("plm_download.worker_log_tc_macro_convert"))
                    conv_ok = convert_to_pure_xlsx(downloaded_path, clean_xlsx)
                    if conv_ok and clean_xlsx.exists() and clean_xlsx.stat().st_size > 0:
                        raw_source = clean_xlsx
                    else:
                        self.log_message.emit(t("plm_download.worker_log_tc_macro_fallback"))
                        raw_source = downloaded_path
                else:
                    raw_source = downloaded_path

                # Validate exported Excel has mandatory KTCT_Trong / Parts Text columns BEFORE saving to backup cache
                if not is_valid_raw_plm_excel(raw_source):
                    diag_info = inspect_raw_plm_excel_diagnostics(raw_source)
                    logger.warning("Rejected raw TC24 export for %s (%s)", part, diag_info)
                    raise InvalidPLMExportColumnsError(
                        t("plm_download.worker_err_tc_ktct_missing", part=part)
                    )

                bak_dir.mkdir(parents=True, exist_ok=True)
                shutil.copy2(raw_source, bak_dir / f"PLM_{part}.xlsx")
                self.log_message.emit(
                    t(
                        "plm_download.worker_log_tc_saved_backup",
                        bak_dir=bak_dir_name,
                        part=part,
                    )
                )

                orig_c, final_c = standardize_plm_file(
                    raw_source,
                    target_dest,
                    prune_electrical=self.tc_auto_standardize,
                    validate_item_names=True,
                )
                self.log_message.emit(
                    t(
                        "plm_download.worker_log_tc_download_ok",
                        orig=f"{orig_c:,}",
                        final=f"{final_c:,}",
                    )
                )

                # Close Export command panel cleanly so session stays ready for the next part
                try:
                    close_btns = driver.find_elements(
                        By.CSS_SELECTOR,
                        "button[command-id='Awp0ClosePanel'], button.aw-commands-close, button[aria-label='Close'], button[title='Close']",
                    )
                    for cb in close_btns:
                        if cb.is_displayed():
                            driver.execute_script("arguments[0].click();", cb)
                            time.sleep(0.5)
                except Exception:
                    pass

            # Apply BolocBom model filtering if requested (honest reporting when 0 rules exist)
            if self.apply_bolocbom and target_dest.exists() and self.tc_auto_standardize:
                try:
                    from src.core.model_pruner import ModelPruner

                    self.log_message.emit(
                        t("plm_download.worker_log_bolocbom_start", model=part_model)
                    )
                    pruner = ModelPruner()
                    prune_res = pruner.prune_file(
                        input_path=target_dest,
                        output_path=target_dest,
                        model_name=part_model,
                        create_backup=False,
                    )
                    rules_applied = int(prune_res.get("rules_count", 0) or 0)
                    pruned_rows = int(prune_res.get("final_rows", 0) or 0)
                    if rules_applied > 0:
                        self.log_message.emit(
                            t(
                                "plm_download.worker_log_bolocbom_ok",
                                model=part_model,
                                rows=f"{pruned_rows:,}",
                            )
                        )
                    else:
                        self.log_message.emit(
                            t(
                                "plm_download.worker_log_bolocbom_no_rules",
                                model=part_model,
                                rows=f"{pruned_rows:,}",
                            )
                        )
                except Exception as prune_err:
                    self.log_message.emit(
                        t(
                            "plm_download.worker_log_bolocbom_warn",
                            model=part_model,
                            error=prune_err,
                        )
                    )

            # Smart Production Workspace Routing (flat & <Model>/<Stage>/<YYYY.MM>/<PartCode>/)
            if target_dest.exists():
                self._route_downloaded_file(
                    router=workspace_router,
                    file_path=target_dest,
                    part=part,
                    source_type="PLM",
                )

            return tc_client
        finally:
            if part_scratch is not None and part_scratch.exists():
                try:
                    shutil.rmtree(part_scratch, ignore_errors=True)
                except Exception:
                    pass

    def _execute_run(self, total_parts: int) -> None:
        self.dest_dir.mkdir(parents=True, exist_ok=True)
        self.sync_summary = BOMSyncSummary()
        workspace_router = BOMWorkspaceRouter(max_depth=4)

        plm_success = 0
        sap_success = 0
        error_messages: List[str] = []

        steps_per_part = 2 if self.mode == MODE_BOTH else 1
        total_steps = total_parts * steps_per_part
        current_step = 0

        self.progress.emit(
            2,
            t("plm_download.worker_prog_start", total=total_parts, mode=self.mode),
        )
        self.log_message.emit(t("plm_download.worker_log_start_banner"))
        self.log_message.emit(t("plm_download.worker_log_mode", mode=self.mode))
        self.log_message.emit(t("plm_download.worker_log_count", count=total_parts))
        self.log_message.emit(t("plm_download.worker_log_dest", path=self.dest_dir))

        # ---------------------------------------------------------------------
        # 1. Teamcenter TC24 PLM Download (Single reusable session + Auto-Retry Pass)
        # ---------------------------------------------------------------------
        if self.mode in (MODE_BOTH, MODE_PLM):
            self.log_message.emit(
                t("plm_download.worker_log_step1_tc", account=self.tc_account)
            )
            self.log_message.emit(t("plm_download.worker_log_step1_note"))

            tc_client = None
            try:
                from src.security.credentials import CredentialManager

                download_scratch = Path("scratch/downloads").resolve()
                download_scratch.mkdir(parents=True, exist_ok=True)

                tc_user = self.tc_account.strip() or "vn_pe02"
                tc_pass = tc_user
                try:
                    stored_creds = CredentialManager.get_credentials("PM_SOSANHBOM_TC2412")
                    if stored_creds and stored_creds.username == tc_user and stored_creds.password:
                        tc_pass = stored_creds.password
                except Exception:
                    pass

                failed_tc_items: List[BOMDownloadItem] = []
                consecutive_login_failures = 0

                for idx, item in enumerate(self.items, 1):
                    part = item.part_number
                    current_step += 1
                    pct = int((current_step - 1) / total_steps * 95) + 2
                    self.progress.emit(
                        pct,
                        t(
                            "plm_download.worker_prog_tc_item",
                            step=current_step,
                            total_steps=total_steps,
                            part=part,
                        ),
                    )
                    self.log_message.emit(
                        t(
                            "plm_download.worker_log_tc_item_header",
                            idx=idx,
                            total=total_parts,
                            part=part,
                        )
                    )

                    if consecutive_login_failures >= 2:
                        err_msg = t("plm_download.worker_err_tc_login_aborted", part=part)
                        error_messages.append(f"TC24 ({part}): {err_msg}")
                        self.log_message.emit(f"   [SKIP] {err_msg}")
                        continue

                    try:
                        tc_client = self._process_single_tc_part(
                            part=part,
                            tc_client=tc_client,
                            download_scratch=download_scratch,
                            tc_user=tc_user,
                            tc_pass=tc_pass,
                            workspace_router=workspace_router,
                        )
                        consecutive_login_failures = 0
                        plm_success += 1
                    except Exception as exc:
                        import traceback

                        tc_client = tc_client if tc_client is not None else self._active_tc_client
                        logger.warning("TC24 Pass 1 error for %s: %s\n%s", part, exc, traceback.format_exc())
                        is_login_err = "teamcenter login failed" in str(exc).lower()
                        if is_login_err:
                            consecutive_login_failures += 1
                            self._close_tc_client_safely(tc_client)
                            tc_client = None
                        elif self._is_browser_session_dead(exc):
                            self._close_tc_client_safely(tc_client)
                            tc_client = None

                        if consecutive_login_failures >= 2:
                            error_messages.append(f"TC24 ({part}): {sanitize_error_for_user(exc)}")
                            self.log_message.emit(
                                t("plm_download.worker_log_tc_item_error", part=part, error=exc)
                            )
                        else:
                            failed_tc_items.append(item)
                            self.log_message.emit(
                                t("plm_download.worker_log_tc_will_retry", part=part, error=exc)
                            )

                # Automatic Retry Pass with a clean browser session for transient TC24 failures
                if failed_tc_items and consecutive_login_failures < 2:
                    self._close_tc_client_safely(tc_client)
                    tc_client = None
                    self.log_message.emit(
                        t("plm_download.worker_log_tc_retry_banner", count=len(failed_tc_items))
                    )
                    for r_idx, item in enumerate(failed_tc_items, 1):
                        part = item.part_number
                        self.log_message.emit(
                            t(
                                "plm_download.worker_log_tc_retry_item",
                                idx=r_idx,
                                total=len(failed_tc_items),
                                part=part,
                            )
                        )
                        try:
                            tc_client = self._process_single_tc_part(
                                part=part,
                                tc_client=tc_client,
                                download_scratch=download_scratch,
                                tc_user=tc_user,
                                tc_pass=tc_pass,
                                workspace_router=workspace_router,
                            )
                            plm_success += 1
                            self.log_message.emit(
                                t("plm_download.worker_log_tc_retry_ok", part=part)
                            )
                        except Exception as retry_exc:
                            import traceback

                            tc_client = tc_client if tc_client is not None else self._active_tc_client
                            logger.error(
                                "TC24 Retry failed for %s: %s\n%s",
                                part,
                                retry_exc,
                                traceback.format_exc(),
                            )
                            if self._is_browser_session_dead(retry_exc) or "teamcenter login failed" in str(retry_exc).lower():
                                self._close_tc_client_safely(tc_client)
                                tc_client = None
                            error_messages.append(f"TC24 ({part}): {sanitize_error_for_user(retry_exc)}")
                            self.log_message.emit(
                                t("plm_download.worker_log_tc_item_error", part=part, error=retry_exc)
                            )
                elif failed_tc_items:
                    for item in failed_tc_items:
                        part = item.part_number
                        err_msg = t("plm_download.worker_err_tc_login_aborted", part=part)
                        error_messages.append(f"TC24 ({part}): {err_msg}")

            except Exception as outer_tc_exc:
                error_messages.append(
                    t("plm_download.worker_err_tc_connect", error=sanitize_error_for_user(outer_tc_exc))
                )
                self.log_message.emit(
                    t("plm_download.worker_log_tc_connect_error", error=outer_tc_exc)
                )
            finally:
                self._close_tc_client_safely(tc_client)
                tc_client = None

        # ---------------------------------------------------------------------
        # 2. SAP R3 CS12 Multilevel BOM Download (Uses per-BOM or default date)
        # ---------------------------------------------------------------------
        if self.mode in (MODE_BOTH, MODE_SAP):
            self.log_message.emit(
                t(
                    "plm_download.worker_log_step2_sap",
                    plant=self.sap_plant,
                    usage=self.sap_bom_usage,
                )
            )
            conn_mgr = None
            sap_service = None
            try:
                try:
                    from src.automation.sap.connection import SAPConnectionManager
                    from src.automation.sap.cs12 import CS12Service
                    from src.automation.sap.models import CS12Params, SAPCredentials

                    self.log_message.emit(t("plm_download.worker_log_sap_connecting"))
                    sap_creds = SAPCredentials.from_settings(prefer_plant=self.sap_plant)
                    conn_mgr = SAPConnectionManager(credentials=sap_creds)
                    session = conn_mgr.get_or_create_session()
                    _minimize_sap_window(session)

                    def _on_sap_status(msg: str) -> None:
                        self.log_message.emit(msg)

                    # Dynamic session management: pass connection_manager so CS12Service can auto-reconnect on RPC loss
                    sap_service = CS12Service(
                        session=session,
                        connection_manager=conn_mgr,
                        status_callback=_on_sap_status,
                        on_session_refreshed=_minimize_sap_window,
                    )
                    self.log_message.emit(t("plm_download.worker_log_sap_connected"))
                except Exception as conn_exc:
                    sap_tip = t("plm_download.worker_sap_tip")
                    error_messages.append(
                        t(
                            "plm_download.worker_err_sap_connect",
                            error=sanitize_error_for_user(conn_exc),
                            tip=sap_tip,
                        )
                    )
                    self.log_message.emit(
                        t("plm_download.worker_log_sap_connect_failed", error=conn_exc)
                    )
                    self.log_message.emit(f"    ({sap_tip})")

                for idx, item in enumerate(self.items, 1):
                    part = item.part_number
                    eff_date = self.custom_dates_map.get(part, self.sap_default_date)
                    date_str = format_date(eff_date)
                    date_tag = (
                        t("plm_download.worker_date_custom", date=date_str)
                        if part in self.custom_dates_map
                        else t("plm_download.worker_date_default", date=date_str)
                    )

                    current_step += 1
                    pct = int((current_step - 1) / total_steps * 95) + 2
                    self.progress.emit(
                        pct,
                        t(
                            "plm_download.worker_prog_sap_item",
                            step=current_step,
                            total_steps=total_steps,
                            part=part,
                        ),
                    )
                    self.log_message.emit(
                        t(
                            "plm_download.worker_log_sap_item_header",
                            idx=idx,
                            total=total_parts,
                            part=part,
                            date_tag=date_tag,
                        )
                    )

                    if sap_service is None:
                        error_messages.append(t("plm_download.worker_err_sap_skipped", part=part))
                        self.log_message.emit(
                            t("plm_download.worker_log_sap_skipped", part=part)
                        )
                        continue

                    try:
                        params = CS12Params(
                            material=part,
                            plant=self.sap_plant,
                            bom_usage=self.sap_bom_usage,
                            alternative=self.sap_alternative,
                            valid_date=eff_date,
                            destination_dir=self.dest_dir,
                        )
                        export_result = sap_service.execute_cs12_and_export(params)
                        if export_result.success:
                            self.log_message.emit(
                                t(
                                    "plm_download.worker_log_sap_export_ok",
                                    filename=params.expected_filename,
                                    sec=f"{export_result.execution_time_sec:.1f}",
                                )
                            )
                            sap_success += 1

                            sap_out_file = export_result.file_path or params.target_file_path
                            if not sap_out_file or not Path(sap_out_file).exists():
                                sap_out_file = pick_latest_file(list(self.dest_dir.glob(f"R3_{part}*")))
                            if sap_out_file and Path(sap_out_file).exists():
                                self._route_downloaded_file(
                                    router=workspace_router,
                                    file_path=Path(sap_out_file),
                                    part=part,
                                    source_type="R3",
                                )
                        else:
                            error_messages.append(f"SAP R3 ({part}): {export_result.error_message}")
                            self.log_message.emit(
                                t(
                                    "plm_download.worker_log_sap_export_err",
                                    part=part,
                                    error=export_result.error_message,
                                )
                            )
                    except Exception as sap_err:
                        error_messages.append(f"SAP R3 ({part}): {sanitize_error_for_user(sap_err)}")
                        self.log_message.emit(
                            t("plm_download.worker_log_sap_item_error", part=part, error=sap_err)
                        )
            finally:
                if conn_mgr is not None and self.sap_auto_logout:
                    try:
                        if sap_service is not None or conn_mgr.is_connected():
                            self.log_message.emit(t("plm_download.worker_log_sap_logging_out"))
                            logged_off = conn_mgr.logoff_and_exit(close_saplogon=True)
                            if logged_off:
                                self.log_message.emit(t("plm_download.worker_log_sap_logged_out_ok"))
                            else:
                                self.log_message.emit(t("plm_download.worker_log_sap_already_closed"))
                        else:
                            conn_mgr.logoff_and_exit(close_saplogon=True)
                    except Exception as logout_err:
                        self.log_message.emit(
                            t("plm_download.worker_log_sap_logout_warn", error=logout_err)
                        )
                    finally:
                        sap_service = None
                        session = None
                        if conn_mgr is not None:
                            try:
                                conn_mgr.disconnect()
                            except Exception:
                                pass
                            conn_mgr = None

        # ---------------------------------------------------------------------
        # Final Summary & Accurate Outcome
        # ---------------------------------------------------------------------
        total_ops = total_parts * (2 if self.mode == MODE_BOTH else 1)
        successful_ops = (plm_success if self.mode in (MODE_BOTH, MODE_PLM) else 0) + \
                         (sap_success if self.mode in (MODE_BOTH, MODE_SAP) else 0)

        summary_lines = []
        if self.mode in (MODE_BOTH, MODE_PLM):
            summary_lines.append(
                t("plm_download.worker_summary_tc", success=plm_success, total=total_parts)
            )
        if self.mode in (MODE_BOTH, MODE_SAP):
            summary_lines.append(
                t("plm_download.worker_summary_sap", success=sap_success, total=total_parts)
            )
        if self.sync_summary.placed_count > 0:
            summary_lines.append(
                t("plm_download.worker_summary_routed", count=self.sync_summary.placed_count)
            )
        if self.sync_summary.unmatched_count > 0:
            summary_lines.append(
                t("plm_download.worker_summary_unmatched", count=self.sync_summary.unmatched_count)
            )
        if self.sync_summary.inheritance_update_targets:
            summary_lines.append(
                t(
                    "plm_download.worker_summary_needs_update",
                    count=len(self.sync_summary.inheritance_update_targets),
                )
            )

        full_summary = "\n".join(summary_lines)

        if successful_ops == 0:
            final_status = t("plm_download.worker_status_failed", total=total_ops)
            self.progress.emit(100, final_status)
        elif successful_ops < total_ops:
            final_status = t(
                "plm_download.worker_status_partial",
                success=successful_ops,
                total=total_ops,
            )
            self.progress.emit(100, final_status)
        else:
            final_status = t(
                "plm_download.worker_status_complete",
                success=successful_ops,
                total=total_ops,
            )
            self.progress.emit(100, final_status)

        self.log_message.emit(t("plm_download.worker_log_summary_header", summary=full_summary))
        if error_messages:
            self.log_message.emit(
                t("plm_download.worker_log_errors_header", count=len(error_messages))
            )
            for err in error_messages:
                self.log_message.emit(f"   * {err}")

        self.successful_ops = successful_ops
        self.total_ops = total_ops
        self.error_messages = error_messages

        has_success = (plm_success > 0) or (sap_success > 0)
        self.finished.emit(has_success, full_summary)


class BOMScanDialog(QDialog):
    """Dialog allowing users to inspect and select BOM part numbers based on their PLM and SAP R3 file status."""

    def __init__(
        self,
        parent: QWidget | None = None,
        dest_dir: Path | None = None,
        project_parts: Optional[List[str]] = None,
        config_path: Path | None = None,
        extra_roots: Optional[List[Path]] = None,
        known_machine_dirs: Optional[Dict[str, Path]] = None,
    ) -> None:
        super().__init__(parent)
        self.dest_dir = Path(dest_dir or VIRGO_DIR)
        self.project_parts = [p.strip().upper() for p in (project_parts or []) if p.strip()]
        self.extra_roots = list(extra_roots or [])
        self.known_machine_dirs = dict(known_machine_dirs or {})
        self.config_path = config_path or (
            DEFAULT_CONFIG_PATH if DEFAULT_CONFIG_PATH.exists() else FALLBACK_CONFIG_PATH
        )
        self.selected_parts: List[str] = []
        self._scanned_items: List[BOMPartStatus] = []

        self.setWindowTitle(t("plm_scan.title"))
        self._is_compact = False
        self._init_ui()
        self._is_compact = apply_smart_dialog_geometry(
            self,
            ideal_w=800,
            ideal_h=530,
            min_w=580,
            min_h=360,
            max_w_ratio=0.92,
            max_h_ratio=0.84,
            margin_bottom=20,
        )
        self._refresh_scan()
        get_i18n().subscribe(self.retranslate_ui)

    def showEvent(self, event: Any) -> None:
        """Ensure scan dialog is securely clamped within available screen boundaries."""
        super().showEvent(event)
        ensure_window_fits_screen(self, margin_bottom=20)

    def _init_ui(self) -> None:
        theme_mgr = get_theme_manager()
        self.setWindowIcon(theme_mgr.get_styled_icon("search"))

        layout = QVBoxLayout(self)
        layout.setContentsMargins(14, 14, 14, 14)
        layout.setSpacing(10)

        # 1. Source selector
        self.source_group = QGroupBox(t("plm_scan.group_source"))
        sg_layout = QVBoxLayout(self.source_group)
        sg_layout.setSpacing(6)

        self.btn_group_source = QButtonGroup(self)

        row_folder = QHBoxLayout()
        self.rb_folder = QRadioButton(t("plm_scan.rb_folder"))
        self.rb_folder.setChecked(True)
        self.btn_group_source.addButton(self.rb_folder)
        row_folder.addWidget(self.rb_folder)

        self.edit_scan_dir = QLineEdit(str(self.dest_dir))
        self.edit_scan_dir.setFont(QFont("Consolas", 9))
        self.edit_scan_dir.setReadOnly(True)
        row_folder.addWidget(self.edit_scan_dir, stretch=1)

        self.btn_browse_scan = QPushButton(t("plm_scan.btn_browse"))
        self.btn_browse_scan.setIcon(theme_mgr.get_styled_icon("folder"))
        self.btn_browse_scan.clicked.connect(self._browse_scan_dir)
        row_folder.addWidget(self.btn_browse_scan)
        sg_layout.addLayout(row_folder)

        # Project source radio
        row_proj = QHBoxLayout()
        proj_count = len(self.project_parts)
        proj_text = (
            t("plm_scan.rb_project_count", count=proj_count)
            if proj_count > 0
            else t("plm_scan.rb_project_empty")
        )
        self.rb_project = QRadioButton(proj_text)
        self.rb_project.setEnabled(proj_count > 0)
        self.btn_group_source.addButton(self.rb_project)
        row_proj.addWidget(self.rb_project)
        row_proj.addStretch()

        self.btn_refresh = QPushButton(t("plm_scan.btn_rescan"))
        self.btn_refresh.setIcon(theme_mgr.get_styled_icon("refresh"))
        self.btn_refresh.clicked.connect(self._refresh_scan)
        row_proj.addWidget(self.btn_refresh)
        sg_layout.addLayout(row_proj)

        self.rb_folder.toggled.connect(self._on_source_toggled)
        layout.addWidget(self.source_group)

        # 2. Quick Filter Toolbar
        is_dark = theme_mgr.is_dark()
        filter_box = QHBoxLayout()
        self.filter_lbl = QLabel(t("plm_scan.lbl_quick_filter"))
        self.filter_lbl.setStyleSheet(f"color: {'#E2E8F0' if is_dark else '#1E293B'}; font-size: 11.5px;")
        filter_box.addWidget(self.filter_lbl)

        self.btn_sel_all = QPushButton(t("plm_scan.btn_sel_all_init"))
        self.btn_sel_all.setStyleSheet("padding: 3px 8px; font-weight: bold;")
        self.btn_sel_all.clicked.connect(self._select_all)
        filter_box.addWidget(self.btn_sel_all)

        self.btn_sel_missing_r3 = QPushButton(t("plm_scan.btn_sel_missing_r3_init"))
        r3_bg = "#451A03" if is_dark else "#FEF3C7"
        r3_fg = "#FCD34D" if is_dark else "#92400E"
        r3_bd = "#D97706" if is_dark else "#FDE68A"
        self.btn_sel_missing_r3.setStyleSheet(
            f"background-color: {r3_bg}; color: {r3_fg}; border: 1px solid {r3_bd}; font-weight: bold; padding: 3px 8px; border-radius: 4px;"
        )
        self.btn_sel_missing_r3.clicked.connect(self._select_missing_r3)
        filter_box.addWidget(self.btn_sel_missing_r3)

        self.btn_sel_missing_plm = QPushButton(t("plm_scan.btn_sel_missing_plm_init"))
        plm_bg = "#0C4A6E" if is_dark else "#E0F2FE"
        plm_fg = "#7DD3FC" if is_dark else "#0369A1"
        plm_bd = "#0284C7" if is_dark else "#BAE6FD"
        self.btn_sel_missing_plm.setStyleSheet(
            f"background-color: {plm_bg}; color: {plm_fg}; border: 1px solid {plm_bd}; font-weight: bold; padding: 3px 8px; border-radius: 4px;"
        )
        self.btn_sel_missing_plm.clicked.connect(self._select_missing_plm)
        filter_box.addWidget(self.btn_sel_missing_plm)

        self.btn_sel_missing_both = QPushButton(t("plm_scan.btn_sel_missing_both_init"))
        mb_bg = "#7F1D1D" if is_dark else "#FEE2E2"
        mb_fg = "#FCA5A5" if is_dark else "#991B1B"
        mb_bd = "#DC2626" if is_dark else "#FECACA"
        self.btn_sel_missing_both.setStyleSheet(
            f"background-color: {mb_bg}; color: {mb_fg}; border: 1px solid {mb_bd}; font-weight: bold; padding: 3px 8px; border-radius: 4px;"
        )
        self.btn_sel_missing_both.clicked.connect(self._select_missing_both)
        filter_box.addWidget(self.btn_sel_missing_both)

        self.btn_sel_complete = QPushButton(t("plm_scan.btn_sel_complete_init"))
        cmp_bg = "#064E3B" if is_dark else "#DCFCE7"
        cmp_fg = "#6EE7B7" if is_dark else "#166534"
        cmp_bd = "#059669" if is_dark else "#BBF7D0"
        self.btn_sel_complete.setStyleSheet(
            f"background-color: {cmp_bg}; color: {cmp_fg}; border: 1px solid {cmp_bd}; padding: 3px 8px; border-radius: 4px;"
        )
        self.btn_sel_complete.clicked.connect(self._select_complete)
        filter_box.addWidget(self.btn_sel_complete)

        self.btn_sel_none = QPushButton(t("plm_scan.btn_sel_none"))
        self.btn_sel_none.setStyleSheet("padding: 3px 8px;")
        self.btn_sel_none.clicked.connect(self._select_none)
        filter_box.addWidget(self.btn_sel_none)

        filter_box.addStretch()
        layout.addLayout(filter_box)

        # 3. Status Table
        self.table = QTableWidget(0, 5)
        self.table.setHorizontalHeaderLabels([
            t("plm_scan.col_select"),
            t("plm_scan.col_part"),
            t("plm_scan.col_plm_status"),
            t("plm_scan.col_r3_status"),
            t("plm_scan.col_summary"),
        ])
        setup_interactive_table(
            self.table,
            default_widths={0: 60, 1: 130, 2: 170, 3: 170, 4: 200},
            min_widths={0: 48, 1: 100, 2: 120, 3: 120, 4: 130},
            stretch_cols=[2, 3, 4],
        )
        self.table.verticalHeader().setDefaultSectionSize(28)
        self.table.setShowGrid(True)
        self.table.setAlternatingRowColors(True)
        self.table.setStyleSheet(f"QTableWidget {{ gridline-color: {'#334155' if is_dark else '#CBD5E1'}; }}")
        self.table.itemChanged.connect(self._on_table_item_changed)
        layout.addWidget(self.table, stretch=1)

        # 4. Bottom bar
        bottom_layout = QHBoxLayout()

        self.chk_auto_suggest = QCheckBox(t("plm_scan.chk_auto_suggest"))
        self.chk_auto_suggest.setChecked(is_bom_scan_suggestion_enabled(self.config_path))
        self.chk_auto_suggest.toggled.connect(self._on_toggle_suggestion_pref)
        bottom_layout.addWidget(self.chk_auto_suggest)

        bottom_layout.addStretch()

        self.lbl_selected_summary = QLabel(t("plm_scan.lbl_selected_init"))
        self.lbl_selected_summary.setStyleSheet(f"font-weight: bold; color: {'#F8FAFC' if is_dark else '#0F172A'};")
        bottom_layout.addWidget(self.lbl_selected_summary)

        self.btn_apply_filter = QPushButton(t("plm_scan.btn_apply_filter"))
        self.btn_apply_filter.setFont(QFont("Calibri", 9, QFont.Weight.Bold))
        self.btn_apply_filter.setStyleSheet(
            "background-color: #2563EB; color: white; border-radius: 4px; padding: 6px 12px;"
        )
        self.btn_apply_filter.setToolTip(t("plm_scan.tooltip_apply_filter"))
        self.btn_apply_filter.clicked.connect(self._on_apply_standalone_filter)
        bottom_layout.addWidget(self.btn_apply_filter)

        self.btn_confirm = QPushButton(t("plm_scan.btn_confirm"))
        self.btn_confirm.setIcon(theme_mgr.get_styled_icon("download", color="#FFFFFF"))
        self.btn_confirm.setStyleSheet(
            "background-color: #059669; color: white; font-weight: bold; padding: 6px 14px; border-radius: 4px;"
        )
        self.btn_confirm.clicked.connect(self._confirm_selection)
        bottom_layout.addWidget(self.btn_confirm)

        self.btn_close = QPushButton(t("common.close"))
        self.btn_close.clicked.connect(self.reject)
        bottom_layout.addWidget(self.btn_close)

        layout.addLayout(bottom_layout)

    def retranslate_ui(self, _lang: str | None = None) -> None:
        self.setWindowTitle(t("plm_scan.title"))
        self.source_group.setTitle(t("plm_scan.group_source"))
        self.rb_folder.setText(t("plm_scan.rb_folder"))
        self.btn_browse_scan.setText(t("plm_scan.btn_browse"))
        proj_count = len(self.project_parts)
        self.rb_project.setText(
            t("plm_scan.rb_project_count", count=proj_count)
            if proj_count > 0
            else t("plm_scan.rb_project_empty")
        )
        self.btn_refresh.setText(t("plm_scan.btn_rescan"))
        self.filter_lbl.setText(t("plm_scan.lbl_quick_filter"))
        self.btn_sel_none.setText(t("plm_scan.btn_sel_none"))
        self.table.setHorizontalHeaderLabels([
            t("plm_scan.col_select"),
            t("plm_scan.col_part"),
            t("plm_scan.col_plm_status"),
            t("plm_scan.col_r3_status"),
            t("plm_scan.col_summary"),
        ])
        self.chk_auto_suggest.setText(t("plm_scan.chk_auto_suggest"))
        self.btn_apply_filter.setText(t("plm_scan.btn_apply_filter"))
        self.btn_apply_filter.setToolTip(t("plm_scan.tooltip_apply_filter"))
        self.btn_confirm.setText(t("plm_scan.btn_confirm"))
        self.btn_close.setText(t("common.close"))
        self._refresh_scan()

    def _on_apply_standalone_filter(self) -> None:
        """Open Standalone BOM Filtering dialog initialized with the current scan directory."""
        from src.gui.standalone_bom_filter_dialog import StandaloneBOMFilterDialog
        dlg = StandaloneBOMFilterDialog(
            initial_path=self.dest_dir if self.dest_dir and self.dest_dir.exists() else None,
            parent=self,
        )
        dlg.exec()

    def _browse_scan_dir(self) -> None:
        folder = QFileDialog.getExistingDirectory(
            self,
            t("plm_scan.browse_dialog_title"),
            str(self.dest_dir),
        )
        if folder:
            self.dest_dir = Path(folder)
            self.edit_scan_dir.setText(str(self.dest_dir))
            self._refresh_scan()

    def _on_source_toggled(self) -> None:
        self._refresh_scan()

    def _on_toggle_suggestion_pref(self, checked: bool) -> None:
        set_bom_scan_suggestion_enabled(checked, self.config_path)

    def _refresh_scan(self) -> None:
        extra = self.project_parts if self.rb_project.isChecked() else None
        all_items = scan_bom_directory(
            self.dest_dir,
            extra_parts=extra,
            extra_roots=self.extra_roots,
            known_machine_dirs=self.known_machine_dirs,
        )

        if self.rb_project.isChecked() and self.project_parts:
            # Filter strictly to project parts
            proj_set = set(self.project_parts)
            self._scanned_items = [itm for itm in all_items if itm.part_number in proj_set]
        else:
            self._scanned_items = all_items

        self.table.blockSignals(True)
        self.table.setRowCount(len(self._scanned_items))

        count_missing_r3 = 0
        count_missing_plm = 0
        count_missing_both = 0
        count_complete = 0

        for r, itm in enumerate(self._scanned_items):
            if itm.needs_r3:
                count_missing_r3 += 1
            elif itm.needs_plm:
                count_missing_plm += 1
            elif itm.needs_both:
                count_missing_both += 1
            elif itm.is_complete:
                count_complete += 1

            # Col 0: Checkbox
            chk_item = QTableWidgetItem()
            chk_item.setFlags(Qt.ItemFlag.ItemIsUserCheckable | Qt.ItemFlag.ItemIsEnabled)
            # Default check items that have missing parts (R3, PLM, or newly added empty folders)
            if itm.needs_r3 or itm.needs_plm or itm.needs_both:
                chk_item.setCheckState(Qt.CheckState.Checked)
            else:
                chk_item.setCheckState(Qt.CheckState.Unchecked)
            self.table.setItem(r, 0, chk_item)

            # Col 1: Part number
            p_item = QTableWidgetItem(itm.part_number)
            p_item.setFont(QFont("Consolas", 10, QFont.Weight.Bold))
            p_item.setFlags(p_item.flags() & ~Qt.ItemFlag.ItemIsEditable)
            self.table.setItem(r, 1, p_item)

            # Col 2: PLM status
            if itm.has_plm:
                sz_str = f"{itm.plm_size // 1024:,} KB" if itm.plm_size > 0 else t("plm_scan.has_file")
                plm_text = t("plm_scan.file_present", size=sz_str)
                plm_color = QColor("#059669")
            else:
                plm_text = t("plm_scan.file_missing")
                plm_color = QColor("#DC2626")
            plm_item = QTableWidgetItem(plm_text)
            plm_item.setForeground(plm_color)
            plm_item.setFlags(plm_item.flags() & ~Qt.ItemFlag.ItemIsEditable)
            self.table.setItem(r, 2, plm_item)

            # Col 3: SAP R3 status
            if itm.has_r3:
                sz_str = f"{itm.r3_size // 1024:,} KB" if itm.r3_size > 0 else t("plm_scan.has_file")
                r3_text = t("plm_scan.file_present", size=sz_str)
                r3_color = QColor("#059669")
            else:
                r3_text = t("plm_scan.file_missing")
                r3_color = QColor("#DC2626")
            r3_item = QTableWidgetItem(r3_text)
            r3_item.setForeground(r3_color)
            r3_item.setFlags(r3_item.flags() & ~Qt.ItemFlag.ItemIsEditable)
            self.table.setItem(r, 3, r3_item)

            # Col 4: Summary / Recommendation
            rec_item = QTableWidgetItem(itm.status_summary)
            if itm.is_complete:
                rec_item.setForeground(QColor("#059669"))
            elif itm.needs_r3:
                rec_item.setForeground(QColor("#D97706"))
            elif itm.needs_plm:
                rec_item.setForeground(QColor("#0284C7"))
            else:
                rec_item.setForeground(QColor("#64748B"))
            rec_item.setFlags(rec_item.flags() & ~Qt.ItemFlag.ItemIsEditable)
            self.table.setItem(r, 4, rec_item)

        # If nothing was checked by default (e.g. all complete or all empty), check all
        checked_init = sum(
            1 for r in range(self.table.rowCount())
            if self.table.item(r, 0) and self.table.item(r, 0).checkState() == Qt.CheckState.Checked
        )
        if checked_init == 0 and self.table.rowCount() > 0:
            for r in range(self.table.rowCount()):
                it = self.table.item(r, 0)
                if it:
                    it.setCheckState(Qt.CheckState.Checked)

        self.table.blockSignals(False)
        auto_fit_table_columns(self.table)

        # Update filter button texts
        self.btn_sel_all.setText(t("plm_scan.btn_sel_all_count", count=len(self._scanned_items)))
        self.btn_sel_missing_r3.setText(t("plm_scan.btn_sel_missing_r3_count", count=count_missing_r3))
        self.btn_sel_missing_plm.setText(t("plm_scan.btn_sel_missing_plm_count", count=count_missing_plm))
        self.btn_sel_missing_both.setText(t("plm_scan.btn_sel_missing_both_count", count=count_missing_both))
        self.btn_sel_missing_both.setVisible(count_missing_both > 0)
        self.btn_sel_complete.setText(t("plm_scan.btn_sel_complete_count", count=count_complete))

        self._update_selected_count()

    def _update_selected_count(self) -> None:
        total = self.table.rowCount()
        checked = sum(
            1 for r in range(total)
            if self.table.item(r, 0) and self.table.item(r, 0).checkState() == Qt.CheckState.Checked
        )
        self.lbl_selected_summary.setText(
            t("plm_scan.lbl_selected_count", checked=checked, total=total)
        )

    def _on_table_item_changed(self, item: QTableWidgetItem) -> None:
        if item.column() == 0:
            self._update_selected_count()

    def _select_all(self) -> None:
        self.table.blockSignals(True)
        for r in range(self.table.rowCount()):
            it = self.table.item(r, 0)
            if it:
                it.setCheckState(Qt.CheckState.Checked)
        self.table.blockSignals(False)
        self._update_selected_count()

    def _select_none(self) -> None:
        self.table.blockSignals(True)
        for r in range(self.table.rowCount()):
            it = self.table.item(r, 0)
            if it:
                it.setCheckState(Qt.CheckState.Unchecked)
        self.table.blockSignals(False)
        self._update_selected_count()

    def _select_missing_r3(self) -> None:
        self.table.blockSignals(True)
        for r in range(self.table.rowCount()):
            it = self.table.item(r, 0)
            if it and r < len(self._scanned_items):
                is_target = self._scanned_items[r].needs_r3
                it.setCheckState(Qt.CheckState.Checked if is_target else Qt.CheckState.Unchecked)
        self.table.blockSignals(False)
        self._update_selected_count()

    def _select_missing_plm(self) -> None:
        self.table.blockSignals(True)
        for r in range(self.table.rowCount()):
            it = self.table.item(r, 0)
            if it and r < len(self._scanned_items):
                is_target = self._scanned_items[r].needs_plm
                it.setCheckState(Qt.CheckState.Checked if is_target else Qt.CheckState.Unchecked)
        self.table.blockSignals(False)
        self._update_selected_count()

    def _select_missing_both(self) -> None:
        self.table.blockSignals(True)
        for r in range(self.table.rowCount()):
            it = self.table.item(r, 0)
            if it and r < len(self._scanned_items):
                is_target = self._scanned_items[r].needs_both
                it.setCheckState(Qt.CheckState.Checked if is_target else Qt.CheckState.Unchecked)
        self.table.blockSignals(False)
        self._update_selected_count()

    def _select_complete(self) -> None:
        self.table.blockSignals(True)
        for r in range(self.table.rowCount()):
            it = self.table.item(r, 0)
            if it and r < len(self._scanned_items):
                is_target = self._scanned_items[r].is_complete
                it.setCheckState(Qt.CheckState.Checked if is_target else Qt.CheckState.Unchecked)
        self.table.blockSignals(False)
        self._update_selected_count()

    def _confirm_selection(self) -> None:
        chosen = []
        for r in range(self.table.rowCount()):
            it = self.table.item(r, 0)
            p_it = self.table.item(r, 1)
            if it and it.checkState() == Qt.CheckState.Checked and p_it:
                chosen.append(p_it.text().strip())

        if not chosen:
            QMessageBox.warning(
                self,
                t("plm_scan.msg_none_selected_title"),
                t("plm_scan.msg_none_selected_body"),
            )
            return

        self.selected_parts = chosen
        self.accept()

    def get_selected_parts(self) -> List[str]:
        return self.selected_parts


class NoScrollComboBox(QComboBox):
    """QComboBox that ignores mouse wheel scrolling when closed.

    Prevents accidental item switching when scrolling through the dialog with the mouse wheel.
    The user must explicitly click to open the dropdown and select an item.
    """

    def __init__(self, parent: Optional[QWidget] = None):
        super().__init__(parent)
        self.setFocusPolicy(Qt.FocusPolicy.StrongFocus)

    def wheelEvent(self, e):
        e.ignore()


class PLMDownloadDialog(QDialog):
    """User-friendly, Non-Tech BOM Downloader for Siemens TC24 and SAP R3."""

    def __init__(
        self,
        parent: QWidget | None = None,
        default_dir: Path | None = None,
        initial_model: str | None = None,
        config_path: Path | None = None,
        project_parts: Optional[List[str]] = None,
        known_machine_dirs: Optional[Dict[str, Path]] = None,
        extra_workspace_roots: Optional[List[Path]] = None,
    ) -> None:
        super().__init__(parent)
        self._config_path = config_path or (
            DEFAULT_CONFIG_PATH if DEFAULT_CONFIG_PATH.exists() else FALLBACK_CONFIG_PATH
        )
        self._machine_dict = get_machine_dict_service()
        self._initial_model = initial_model
        self._default_base_dir = default_dir.parent if default_dir else None
        self._project_parts = [p.strip().upper() for p in (project_parts or []) if p.strip()]
        self._known_machine_dirs: Dict[str, Path] = {
            str(k).strip().upper(): Path(v)
            for k, v in (known_machine_dirs or {}).items()
            if str(k).strip() and v
        }
        self._extra_workspace_roots: List[Path] = [Path(r) for r in (extra_workspace_roots or []) if r]
        if default_dir and Path(default_dir) not in self._extra_workspace_roots:
            self._extra_workspace_roots.append(Path(default_dir))
        self._suggestion_dismissed = False
        self._cached_scanned_parts: List[BOMPartStatus] = []
        self.last_sync_summary: Optional[BOMSyncSummary] = None

        fallback_dir = Path(default_dir or VIRGO_DIR)
        self.dest_dir = get_persisted_download_dir(
            model_name=initial_model,
            fallback_dir=fallback_dir,
            config_path=self._config_path,
        )
        self.thread: QThread | None = None
        self.worker: UnifiedBOMDownloadWorker | None = None
        self.current_items: List[BOMDownloadItem] = []
        self._detected_model_name: str | None = None
        self._detected_models_map: Dict[str, str] = {}

        self.setWindowTitle(t("plm_download.title"))
        self._is_compact = False
        self._init_ui()
        self._is_compact = apply_smart_dialog_geometry(
            self,
            ideal_w=880,
            ideal_h=680,
            min_w=640,
            min_h=380,
            max_w_ratio=0.94,
            max_h_ratio=0.86,
            margin_bottom=20,
        )
        self._update_smart_suggestion()
        get_i18n().subscribe(self.retranslate_ui)

    def showEvent(self, event: Any) -> None:
        """Ensure download dialog is safely positioned within available work area."""
        super().showEvent(event)
        ensure_window_fits_screen(self, margin_bottom=20)

    def closeEvent(self, event: Any) -> None:
        """Safely stop any running background worker and thread when closing dialog."""
        self._clean_up_thread()
        super().closeEvent(event)

    def _clean_up_thread(self) -> None:
        """Safely stop and release worker and thread resources."""
        thread = getattr(self, "thread", None)
        if thread is not None:
            if hasattr(thread, "isRunning") and hasattr(thread, "quit"):
                try:
                    if thread.isRunning():
                        thread.quit()
                        if hasattr(thread, "wait"):
                            finished_clean = thread.wait(3000)
                            if not finished_clean and thread.isRunning():
                                # Thread still running (e.g. hung in COM / network call).
                                # Keep reference alive in _stale_threads so Python GC does not invoke
                                # C++ destructor while thread is active, which would cause qFatal abort.
                                if not hasattr(self, "_stale_threads"):
                                    self._stale_threads = []
                                self._stale_threads.append(thread)
                                thread.finished.connect(
                                    lambda t_ref=thread: self._stale_threads.remove(t_ref)
                                    if hasattr(self, "_stale_threads") and t_ref in self._stale_threads
                                    else None
                                )
                                self.thread = None
                except Exception:
                    pass
            if self.thread is not None and hasattr(thread, "deleteLater"):
                try:
                    thread.deleteLater()
                except Exception:
                    pass
            self.thread = None

        worker = getattr(self, "worker", None)
        if worker is not None:
            if hasattr(worker, "deleteLater"):
                try:
                    worker.deleteLater()
                except Exception:
                    pass
            self.worker = None

    def _on_thread_finished(self) -> None:
        """Slot invoked when QThread finishes its event loop."""
        thread = getattr(self, "thread", None)
        if thread is not None:
            if hasattr(thread, "deleteLater"):
                try:
                    thread.deleteLater()
                except Exception:
                    pass
            self.thread = None
        worker = getattr(self, "worker", None)
        if worker is not None:
            if hasattr(worker, "deleteLater"):
                try:
                    worker.deleteLater()
                except Exception:
                    pass
            self.worker = None

    def _init_ui(self) -> None:
        theme_mgr = get_theme_manager()
        self.setWindowIcon(theme_mgr.get_styled_icon("download"))

        main_layout = QVBoxLayout(self)
        main_layout.setContentsMargins(10, 8, 10, 8)
        main_layout.setSpacing(4)

        # ---------------------------------------------------------------------
        # Scroll Area: Chứa Hướng dẫn, Ô nhập BOM, Cấu hình & Nhật ký
        # Giúp co giãn linh hoạt trên mọi độ phân giải màn hình mà không bị che khuất
        # ---------------------------------------------------------------------
        scroll_area = QScrollArea(self)
        scroll_area.setWidgetResizable(True)
        scroll_area.setFrameShape(QFrame.Shape.NoFrame)
        scroll_area.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        scroll_area.setVerticalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAsNeeded)

        scroll_content = QWidget()
        scroll_content.setObjectName("scroll_content")
        layout = QVBoxLayout(scroll_content)
        layout.setContentsMargins(2, 2, 4, 2)
        layout.setSpacing(6 if getattr(self, "_is_compact", False) else 8)

        # Header with non-tech explanation
        is_dark = theme_mgr.is_dark()
        header_box = QGroupBox()
        hdr_bg = "#1E293B" if is_dark else "#f8fafc"
        hdr_bd = "#334155" if is_dark else "#e2e8f0"
        header_box.setStyleSheet(f"background-color: {hdr_bg}; border: 1px solid {hdr_bd}; border-radius: 6px;")
        hb_layout = QVBoxLayout(header_box)
        hb_layout.setContentsMargins(10, 6, 10, 6)
        hb_layout.setSpacing(2)

        self.title_lbl = QLabel(t("plm_download.guide_title"))
        self.title_lbl.setStyleSheet(f"color: {'#F8FAFC' if is_dark else '#1e293b'}; font-size: 13px;")
        hb_layout.addWidget(self.title_lbl)

        self.guide_lbl = QLabel(t("plm_download.guide_steps_html"))
        self.guide_lbl.setStyleSheet(f"color: {'#CBD5E1' if is_dark else '#475569'}; font-size: 11.5px; line-height: 1.4;")
        hb_layout.addWidget(self.guide_lbl)
        layout.addWidget(header_box)

        # ---------------------------------------------------------------------
        # Bước 1: Danh sách mã máy
        # ---------------------------------------------------------------------
        self.part_group = QGroupBox(t("plm_download.step1_title"))
        part_layout = QVBoxLayout(self.part_group)

        # Model Selector and Auto-detection Row
        model_row = QHBoxLayout()
        self.model_lbl = QLabel(t("plm_download.lbl_model"))
        self.model_lbl.setFont(QFont("Calibri", 10, QFont.Weight.Bold))
        model_row.addWidget(self.model_lbl)

        self.combo_model = NoScrollComboBox()
        self.combo_model.setFont(QFont("Calibri", 10))
        self.combo_model.addItem(t("plm_download.combo_model_auto"))
        try:
            for m_name in self._machine_dict.get_model_names():
                self.combo_model.addItem(m_name)
        except Exception as exc:
            logger.warning("Could not load model names: %s", exc)

        if self._initial_model:
            idx = self.combo_model.findText(self._initial_model)
            if idx < 0:
                self.combo_model.addItem(self._initial_model)

        self.combo_model.setCurrentIndex(0)

        self.combo_model.currentIndexChanged.connect(self._on_model_selection_changed)
        model_row.addWidget(self.combo_model, stretch=1)

        self.lbl_model_badge = QLabel("")
        self.lbl_model_badge.setStyleSheet(
            "color: #0369a1; background-color: #e0f2fe; padding: 3px 8px; "
            "border-radius: 4px; border: 1px solid #bae6fd; font-size: 11px;"
        )
        self.lbl_model_badge.setVisible(False)
        model_row.addWidget(self.lbl_model_badge)
        part_layout.addLayout(model_row)

        # BolocBom filter option right under Model row in Step 1
        filter_opt_row = QHBoxLayout()
        filter_opt_row.setContentsMargins(0, 2, 0, 2)
        self.chk_apply_bolocbom = QCheckBox(t("plm_download.chk_apply_bolocbom"))
        self.chk_apply_bolocbom.setChecked(True)
        self.chk_apply_bolocbom.setFont(QFont("Calibri", 10))
        self.chk_apply_bolocbom.setToolTip(t("plm_download.tooltip_apply_bolocbom"))
        filter_opt_row.addWidget(self.chk_apply_bolocbom)
        filter_opt_row.addStretch()
        part_layout.addLayout(filter_opt_row)

        # Toolbar above text edit
        tools_layout = QHBoxLayout()
        self.lbl_count = QLabel(t("plm_download.lbl_count_zero"))
        self.lbl_count.setStyleSheet("color: #64748b; font-size: 12px;")
        tools_layout.addWidget(self.lbl_count)
        tools_layout.addStretch()

        self.btn_scan = QPushButton(t("plm_download.btn_scan"))
        self.btn_scan.setIcon(theme_mgr.get_styled_icon("search"))
        self.btn_scan.setStyleSheet("padding: 4px 10px; font-weight: bold;")
        self.btn_scan.clicked.connect(self._open_scan_dialog)
        tools_layout.addWidget(self.btn_scan)

        self.btn_sync_folders = QPushButton(t("plm_download.btn_sync_folders"))
        self.btn_sync_folders.setIcon(theme_mgr.get_styled_icon("folder"))
        sync_bg = "#064E3B" if is_dark else "#ECFDF5"
        sync_fg = "#6EE7B7" if is_dark else "#047857"
        sync_bd = "#059669" if is_dark else "#A7F3D0"
        self.btn_sync_folders.setStyleSheet(
            f"background-color: {sync_bg}; color: {sync_fg}; border: 1px solid {sync_bd}; padding: 4px 10px; font-weight: bold; border-radius: 4px;"
        )
        self.btn_sync_folders.setToolTip(t("plm_download.tooltip_sync_folders"))
        self.btn_sync_folders.clicked.connect(self._on_sync_loose_files_clicked)
        tools_layout.addWidget(self.btn_sync_folders)

        self.btn_paste = QPushButton(t("plm_download.btn_paste"))
        self.btn_paste.setIcon(theme_mgr.get_styled_icon("clipboard"))
        self.btn_paste.setStyleSheet("padding: 4px 10px; font-weight: bold;")
        self.btn_paste.clicked.connect(self._paste_clipboard)
        tools_layout.addWidget(self.btn_paste)

        self.btn_clear = QPushButton(t("plm_download.btn_clear"))
        self.btn_clear.setIcon(theme_mgr.get_styled_icon("trash-2"))
        self.btn_clear.setStyleSheet("padding: 4px 10px;")
        self.btn_clear.clicked.connect(self._clear_parts)
        tools_layout.addWidget(self.btn_clear)

        part_layout.addLayout(tools_layout)

        # Smart Suggestion Banner (2-row layout so message text is never crushed by action buttons)
        self.banner_frame = QFrame()
        self.banner_frame.setObjectName("smart_banner_frame")
        bn_bg = "#064E3B" if is_dark else "#F0FDF4"
        bn_bd = "#059669" if is_dark else "#86EFAC"
        self.banner_frame.setStyleSheet(
            f"QFrame#smart_banner_frame {{ background-color: {bn_bg}; border: 1px solid {bn_bd}; border-radius: 6px; }}"
        )
        banner_layout = QVBoxLayout(self.banner_frame)
        banner_layout.setContentsMargins(10, 6, 10, 6)
        banner_layout.setSpacing(6)

        banner_top = QHBoxLayout()
        banner_top.setSpacing(6)
        self.lbl_banner_icon = QLabel()
        self.lbl_banner_icon.setPixmap(theme_mgr.get_styled_icon("info", color="#34D399" if is_dark else "#16A34A").pixmap(18, 18))
        self.lbl_banner_msg = QLabel("")
        self.lbl_banner_msg.setWordWrap(True)
        self.lbl_banner_msg.setFont(QFont("Calibri", 10))
        self.lbl_banner_msg.setStyleSheet(f"color: {'#ECFDF5' if is_dark else '#14532D'}; border: none;")
        banner_top.addWidget(self.lbl_banner_icon)
        banner_top.addWidget(self.lbl_banner_msg, stretch=1)

        self.btn_banner_dismiss = QPushButton()
        self.btn_banner_dismiss.setObjectName("btn_banner_dismiss")
        self.btn_banner_dismiss.setIcon(theme_mgr.get_styled_icon("x-circle", color="#94A3B8" if is_dark else "#475569"))
        self.btn_banner_dismiss.setIconSize(QSize(16, 16))
        self.btn_banner_dismiss.setFixedSize(26, 26)
        self.btn_banner_dismiss.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_banner_dismiss.setToolTip(t("plm_download.tooltip_banner_dismiss"))
        self.btn_banner_dismiss.setStyleSheet("""
            QPushButton#btn_banner_dismiss {
                background-color: transparent;
                border: 1px solid transparent;
                border-radius: 4px;
                padding: 0px;
                margin: 0px;
                min-width: 26px;
                max-width: 26px;
                min-height: 26px;
                max-height: 26px;
            }
            QPushButton#btn_banner_dismiss:hover {
                background-color: #FEE2E2;
                border: 1px solid #FCA5A5;
            }
            QPushButton#btn_banner_dismiss:pressed {
                background-color: #FECACA;
                border: 1px solid #F87171;
            }
        """)
        self.btn_banner_dismiss.clicked.connect(self._dismiss_smart_suggestion)
        banner_top.addWidget(self.btn_banner_dismiss)
        banner_layout.addLayout(banner_top)

        banner_btns = QHBoxLayout()
        banner_btns.setSpacing(6)

        self.btn_banner_missing_r3 = QPushButton(t("plm_download.btn_banner_missing_r3_init"))
        self.btn_banner_missing_r3.setStyleSheet(
            "background-color: #D97706; color: white; font-weight: bold; padding: 4px 10px; min-height: 0px; border-radius: 4px;"
        )
        self.btn_banner_missing_r3.clicked.connect(self._on_banner_load_missing_r3)
        banner_btns.addWidget(self.btn_banner_missing_r3)

        self.btn_banner_missing_plm = QPushButton(t("plm_download.btn_banner_missing_plm_init"))
        self.btn_banner_missing_plm.setStyleSheet(
            "background-color: #0284C7; color: white; font-weight: bold; padding: 4px 10px; min-height: 0px; border-radius: 4px;"
        )
        self.btn_banner_missing_plm.clicked.connect(self._on_banner_load_missing_plm)
        banner_btns.addWidget(self.btn_banner_missing_plm)

        self.btn_banner_missing_both = QPushButton(t("plm_download.btn_banner_missing_both_init"))
        self.btn_banner_missing_both.setStyleSheet(
            "background-color: #DC2626; color: white; font-weight: bold; padding: 4px 10px; min-height: 0px; border-radius: 4px;"
        )
        self.btn_banner_missing_both.clicked.connect(self._on_banner_load_missing_both)
        self.btn_banner_missing_both.setVisible(False)
        banner_btns.addWidget(self.btn_banner_missing_both)

        self.btn_banner_all = QPushButton(t("plm_download.btn_banner_all_init"))
        self.btn_banner_all.setStyleSheet(
            "background-color: #2563EB; color: white; font-weight: bold; padding: 4px 10px; min-height: 0px; border-radius: 4px;"
        )
        self.btn_banner_all.clicked.connect(self._on_banner_load_all)
        banner_btns.addWidget(self.btn_banner_all)

        self.btn_banner_scan = QPushButton(t("plm_download.btn_banner_details"))
        self.btn_banner_scan.setObjectName("btn_banner_scan")
        scan_bg = "#1E293B" if is_dark else "#FFFFFF"
        scan_fg = "#F8FAFC" if is_dark else "#1E293B"
        scan_bd = "#475569" if is_dark else "#CBD5E1"
        scan_hov = "#334155" if is_dark else "#F1F5F9"
        self.btn_banner_scan.setStyleSheet(f"""
            QPushButton#btn_banner_scan {{
                background-color: {scan_bg};
                color: {scan_fg};
                border: 1px solid {scan_bd};
                font-weight: 600;
                padding: 4px 10px;
                min-height: 0px;
                border-radius: 4px;
                font-size: 11.5px;
            }}
            QPushButton#btn_banner_scan:hover {{
                background-color: {scan_hov};
                border-color: #94A3B8;
            }}
        """)
        self.btn_banner_scan.clicked.connect(self._open_scan_dialog)
        banner_btns.addWidget(self.btn_banner_scan)
        banner_btns.addStretch()
        banner_layout.addLayout(banner_btns)

        self.banner_frame.setVisible(False)
        part_layout.addWidget(self.banner_frame)

        # Multi-line PlainTextEdit
        self.txt_parts = QPlainTextEdit()
        self.txt_parts.setPlaceholderText(t("plm_download.placeholder_parts"))
        self.txt_parts.setFont(QFont("Consolas", 10))
        min_txt_h = 55 if getattr(self, "_is_compact", False) else 70
        max_txt_h = 85 if getattr(self, "_is_compact", False) else 105
        self.txt_parts.setMinimumHeight(min_txt_h)
        self.txt_parts.setMaximumHeight(max_txt_h)
        self.txt_parts.textChanged.connect(self._on_text_changed)
        part_layout.addWidget(self.txt_parts)

        layout.addWidget(self.part_group)

        # ---------------------------------------------------------------------
        # Bước 2: Cấu hình tải
        # ---------------------------------------------------------------------
        self.config_group = QGroupBox(t("plm_download.step2_title"))
        config_layout = QVBoxLayout(self.config_group)

        self.tab_config = QTabWidget()

        # Tab: Siemens Teamcenter (TC24)
        tc_widget = QWidget()
        tc_layout = QVBoxLayout(tc_widget)
        tc_form = QFormLayout()
        tc_form.setLabelAlignment(Qt.AlignmentFlag.AlignRight)

        self.combo_account = NoScrollComboBox()
        self.combo_account.addItems([
            t("plm_download.account_pe02"),
            t("plm_download.account_pe01"),
            t("plm_download.account_pe03"),
            t("plm_download.account_pe04"),
        ])
        self.lbl_tc_account = QLabel(t("plm_download.lbl_tc_account"))
        tc_form.addRow(self.lbl_tc_account, self.combo_account)

        self.chk_standardize = QCheckBox(t("plm_download.chk_standardize"))
        self.chk_standardize.setChecked(True)
        self.lbl_tc_std = QLabel(t("plm_download.lbl_tc_std"))
        tc_form.addRow(self.lbl_tc_std, self.chk_standardize)
        self.chk_standardize.toggled.connect(self._on_standardize_toggled)
        tc_layout.addLayout(tc_form)

        # Non-tech note for PLM
        self.plm_note = QLabel(t("plm_download.plm_note_html"))
        p_bg = "#0C4A6E" if is_dark else "#f0f9ff"
        p_fg = "#7DD3FC" if is_dark else "#0369a1"
        p_bd = "#0284C7" if is_dark else "#bae6fd"
        self.plm_note.setStyleSheet(f"color: {p_fg}; font-size: 11px; background-color: {p_bg}; padding: 6px; border-radius: 4px; border: 1px solid {p_bd};")
        tc_layout.addWidget(self.plm_note)
        tc_layout.addStretch()

        self.tab_config.addTab(tc_widget, t("plm_download.tab_tc"))

        # Tab: SAP R3
        sap_widget = QWidget()
        sap_layout = QVBoxLayout(sap_widget)

        sap_form = QFormLayout()
        sap_form.setLabelAlignment(Qt.AlignmentFlag.AlignRight)

        from src.automation.sap.models import load_sap_settings_dict

        sap_cfg = load_sap_settings_dict(getattr(self, "_config_path", None))
        default_plant = str(sap_cfg.get("plant", "2200")).strip() or "2200"
        try:
            if (
                get_i18n().current_language == "zh"
                and default_plant == "2200"
                and str(sap_cfg.get("username", "v130474")).strip().lower() == "v130474"
            ):
                default_plant = "2100"
        except Exception:
            pass
        default_usage = str(sap_cfg.get("bom_usage", "pp01")).strip() or "pp01"
        default_alt = str(sap_cfg.get("alternative", "01")).strip() or "01"

        self.edit_sap_plant = QLineEdit(default_plant)
        self.lbl_sap_plant = QLabel(t("plm_download.lbl_sap_plant"))
        sap_form.addRow(self.lbl_sap_plant, self.edit_sap_plant)

        self.edit_sap_usage = QLineEdit(default_usage)
        self.lbl_sap_usage = QLabel(t("plm_download.lbl_sap_usage"))
        sap_form.addRow(self.lbl_sap_usage, self.edit_sap_usage)

        self.edit_sap_alt = QLineEdit(default_alt)
        self.lbl_sap_alt = QLabel(t("plm_download.lbl_sap_alt"))
        sap_form.addRow(self.lbl_sap_alt, self.edit_sap_alt)

        self.date_sap_valid = QDateEdit(QDate.currentDate())
        self.date_sap_valid.setDisplayFormat(get_date_display_format())
        self.date_sap_valid.setCalendarPopup(True)
        self.date_sap_valid.dateChanged.connect(self._on_default_date_changed)
        self.lbl_sap_date = QLabel(t("plm_download.lbl_sap_valid_date"))
        sap_form.addRow(self.lbl_sap_date, self.date_sap_valid)

        sap_layout.addLayout(sap_form)

        # Advanced Option: Checkbox to toggle per-BOM date table
        self.chk_custom_dates = QCheckBox(t("plm_download.chk_custom_dates"))
        self.chk_custom_dates.setFont(QFont("Calibri", 10, QFont.Weight.Bold))
        self.chk_custom_dates.setStyleSheet(f"color: {'#FBBF24' if is_dark else '#b45309'}; margin-top: 4px;")
        self.chk_custom_dates.toggled.connect(self._on_toggle_custom_dates)
        sap_layout.addWidget(self.chk_custom_dates)

        # Embedded Date Allocation Table (Hidden by default, shown when checked)
        self.date_table = QTableWidget(0, 3)
        self.date_table.setShowGrid(True)
        self.date_table.verticalHeader().setDefaultSectionSize(32)
        tbl_bd = "#334155" if is_dark else "#CBD5E1"
        self.date_table.setStyleSheet(f"QTableWidget {{ gridline-color: {tbl_bd}; border: 1px solid {tbl_bd}; }}")
        self.date_table.setHorizontalHeaderLabels([
            t("common.col_no"),
            t("plm_download.col_part"),
            t("plm_download.col_sap_date"),
        ])
        setup_interactive_table(
            self.date_table,
            default_widths={0: 50, 1: 140, 2: 180},
            min_widths={0: 42, 1: 100, 2: 130},
            stretch_cols=[2],
        )
        self.date_table.setMaximumHeight(140)
        self.date_table.setVisible(False)
        sap_layout.addWidget(self.date_table)

        self.sap_note = QLabel(t("plm_download.sap_note_html"))
        s_bg = "#14532D" if is_dark else "#f7fee7"
        s_fg = "#86EFAC" if is_dark else "#4d7c0f"
        s_bd = "#16A34A" if is_dark else "#d9f99d"
        self.sap_note.setStyleSheet(f"color: {s_fg}; font-size: 11px; background-color: {s_bg}; padding: 6px; border-radius: 4px; border: 1px solid {s_bd};")
        sap_layout.addWidget(self.sap_note)

        self.chk_sap_auto_logout = QCheckBox(t("plm_download.chk_sap_auto_logout"))
        self.chk_sap_auto_logout.setChecked(True)
        self.chk_sap_auto_logout.setStyleSheet(f"color: {'#4ADE80' if is_dark else '#15803d'}; font-weight: bold; margin-top: 4px;")
        sap_layout.addWidget(self.chk_sap_auto_logout)

        self.tab_config.addTab(sap_widget, t("plm_download.tab_sap"))
        config_layout.addWidget(self.tab_config)

        # Destination Directory Picker (Shared)
        dest_layout = QHBoxLayout()
        self.dest_lbl = QLabel(t("plm_download.lbl_dest_dir"))
        self.dest_lbl.setFont(QFont("Calibri", 10, QFont.Weight.Bold))
        dest_layout.addWidget(self.dest_lbl)

        self.edit_dest = QLineEdit(str(self.dest_dir))
        self.edit_dest.setFont(QFont("Consolas", 9))
        self.edit_dest.editingFinished.connect(self._on_dest_editing_finished)
        self.btn_browse = QPushButton(t("plm_download.btn_browse"))
        self.btn_browse.setIcon(theme_mgr.get_styled_icon("folder"))
        self.btn_browse.clicked.connect(self._browse_dest_dir)
        dest_layout.addWidget(self.edit_dest)
        dest_layout.addWidget(self.btn_browse)
        config_layout.addLayout(dest_layout)

        self.lbl_backup_preview = QLabel()
        self.lbl_backup_preview.setStyleSheet(f"color: {'#94A3B8' if is_dark else '#475569'}; font-size: 11px; margin-top: 2px;")
        config_layout.addWidget(self.lbl_backup_preview)
        self._update_backup_preview()

        layout.addWidget(self.config_group)

        # Nhật ký hoạt động chi tiết
        self.exec_group = QGroupBox(t("plm_download.group_log"))
        exec_layout = QVBoxLayout(self.exec_group)

        self.log_box = QTextEdit()
        self.log_box.setReadOnly(True)
        self.log_box.setFont(QFont("Consolas", 10))
        log_bg = "#0F172A" if is_dark else "#F8FAFC"
        log_fg = "#E2E8F0" if is_dark else "#0F172A"
        log_bd = "#334155" if is_dark else "#CBD5E1"
        self.log_box.setStyleSheet(f"background-color: {log_bg}; border: 1px solid {log_bd}; color: {log_fg}; font-family: Consolas, monospace;")
        min_log_h = 45 if getattr(self, "_is_compact", False) else 60
        max_log_h = 80 if getattr(self, "_is_compact", False) else 95
        self.log_box.setMinimumHeight(min_log_h)
        self.log_box.setMaximumHeight(max_log_h)
        exec_layout.addWidget(self.log_box)

        layout.addWidget(self.exec_group)

        scroll_area.setWidget(scroll_content)
        main_layout.addWidget(scroll_area, stretch=1)

        # ---------------------------------------------------------------------
        # THANH CỐ ĐỊNH PHÍA ĐÁY CỬA SỔ (PINNED FOOTER):
        # Luôn hiển thị 100% trên mọi độ phân giải màn hình (không bao giờ bị che khuất)
        # ---------------------------------------------------------------------
        bottom_dock = QWidget()
        bottom_dock_layout = QVBoxLayout(bottom_dock)
        bottom_dock_layout.setContentsMargins(0, 0, 0, 0)
        bottom_dock_layout.setSpacing(2)

        # Thanh tiến độ và nhãn trạng thái trực quan
        status_prog_layout = QHBoxLayout()
        self.lbl_status = QLabel(t("plm_download.status_ready"))
        self.lbl_status.setStyleSheet(f"font-style: italic; color: {'#94A3B8' if is_dark else '#475569'}; font-size: 11px;")
        status_prog_layout.addWidget(self.lbl_status, stretch=1)

        self.progress_bar = QProgressBar()
        self.progress_bar.setRange(0, 100)
        self.progress_bar.setValue(0)
        self.progress_bar.setFixedHeight(12)
        self.progress_bar.setTextVisible(True)
        self.progress_bar.setFormat("%p%")
        pbar_bg = "#1E293B" if is_dark else "#F1F5F9"
        pbar_bd = "#334155" if is_dark else "#CBD5E1"
        self.progress_bar.setStyleSheet(f"""
            QProgressBar {{
                border: 1px solid {pbar_bd};
                border-radius: 3px;
                text-align: center;
                height: 12px;
                font-size: 9px;
                font-weight: bold;
                background-color: {pbar_bg};
            }}
            QProgressBar::chunk {{
                background-color: #2563EB;
                border-radius: 2px;
            }}
        """)
        status_prog_layout.addWidget(self.progress_bar, stretch=1)
        bottom_dock_layout.addLayout(status_prog_layout)

        # Bước 3: Nút bấm thực thi
        self.btn_box = QGroupBox(t("plm_download.step3_title"))
        btn_layout = QHBoxLayout(self.btn_box)
        btn_layout.setContentsMargins(8, 4, 8, 4)
        btn_layout.setSpacing(6)

        is_compact = getattr(self, "_is_compact", False)
        btn_padding_primary = "6px 14px" if is_compact else "8px 18px"
        btn_padding_secondary = "6px 10px" if is_compact else "8px 14px"
        btn_font_size = 10 if is_compact else 11

        # Button 1: Download BOTH (Primary - Highly visible)
        self.btn_both = QPushButton(t("plm_download.btn_both"))
        self.btn_both.setIcon(theme_mgr.get_styled_icon("download", color="#FFFFFF"))
        self.btn_both.setFont(QFont("Calibri", btn_font_size, QFont.Weight.Bold))
        self.btn_both.setStyleSheet(
            f"background-color: #2563EB; color: white; padding: {btn_padding_primary}; border-radius: 5px;"
        )
        self.btn_both.clicked.connect(lambda: self._trigger_download(MODE_BOTH))
        btn_layout.addWidget(self.btn_both)

        # Button 2: PLM Only
        self.btn_plm_only = QPushButton(t("plm_download.btn_plm_only"))
        self.btn_plm_only.setIcon(theme_mgr.get_styled_icon("download", color="#FFFFFF"))
        self.btn_plm_only.setFont(QFont("Calibri", 10, QFont.Weight.Bold))
        self.btn_plm_only.setStyleSheet(
            f"background-color: #0284C7; color: white; padding: {btn_padding_secondary}; border-radius: 5px;"
        )
        self.btn_plm_only.clicked.connect(lambda: self._trigger_download(MODE_PLM))
        btn_layout.addWidget(self.btn_plm_only)

        # Button 3: SAP R3 Only
        self.btn_sap_only = QPushButton(t("plm_download.btn_sap_only"))
        self.btn_sap_only.setIcon(theme_mgr.get_styled_icon("download", color="#FFFFFF"))
        self.btn_sap_only.setFont(QFont("Calibri", 10, QFont.Weight.Bold))
        self.btn_sap_only.setStyleSheet(
            f"background-color: #059669; color: white; padding: {btn_padding_secondary}; border-radius: 5px;"
        )
        self.btn_sap_only.clicked.connect(lambda: self._trigger_download(MODE_SAP))
        btn_layout.addWidget(self.btn_sap_only)

        # Button 4: Send Error Log to LAN Server (for remote support across VN/CN/JP)
        self.btn_send_log = QPushButton(self._get_send_log_btn_text())
        self.btn_send_log.setFont(QFont("Calibri", 9, QFont.Weight.Bold))
        snd_bg = "#451A03" if is_dark else "#FEF3C7"
        snd_fg = "#FCD34D" if is_dark else "#92400E"
        self.btn_send_log.setStyleSheet(
            f"background-color: {snd_bg}; color: {snd_fg}; border: 1px solid #F59E0B; padding: {btn_padding_secondary}; border-radius: 5px;"
        )
        self.btn_send_log.setToolTip(self._get_send_log_tooltip_text())
        self.btn_send_log.clicked.connect(self._send_diagnostic_log_manual)
        btn_layout.addWidget(self.btn_send_log)

        self.btn_close = QPushButton(t("common.close"))
        self.btn_close.setFont(QFont("Calibri", 10))
        self.btn_close.setStyleSheet(f"padding: {btn_padding_secondary};")
        self.btn_close.clicked.connect(self.close)
        btn_layout.addWidget(self.btn_close)

        bottom_dock_layout.addWidget(self.btn_box)
        main_layout.addWidget(bottom_dock)

    def retranslate_ui(self, _lang: str | None = None) -> None:
        self.setWindowTitle(t("plm_download.title"))
        self.title_lbl.setText(t("plm_download.guide_title"))
        self.guide_lbl.setText(t("plm_download.guide_steps_html"))
        self.part_group.setTitle(t("plm_download.step1_title"))
        self.model_lbl.setText(t("plm_download.lbl_model"))
        if self.combo_model.count() > 0:
            self.combo_model.setItemText(0, t("plm_download.combo_model_auto"))
        self.chk_apply_bolocbom.setText(t("plm_download.chk_apply_bolocbom"))
        self.chk_apply_bolocbom.setToolTip(t("plm_download.tooltip_apply_bolocbom"))
        self.btn_scan.setText(t("plm_download.btn_scan"))
        if hasattr(self, "btn_sync_folders"):
            self.btn_sync_folders.setText(t("plm_download.btn_sync_folders"))
            self.btn_sync_folders.setToolTip(t("plm_download.tooltip_sync_folders"))
        self.btn_paste.setText(t("plm_download.btn_paste"))
        self.btn_clear.setText(t("plm_download.btn_clear"))
        self.btn_banner_scan.setText(t("plm_download.btn_banner_details"))
        self.btn_banner_dismiss.setToolTip(t("plm_download.tooltip_banner_dismiss"))
        self.txt_parts.setPlaceholderText(t("plm_download.placeholder_parts"))
        self.config_group.setTitle(t("plm_download.step2_title"))
        if self.combo_account.count() >= 4:
            self.combo_account.setItemText(0, t("plm_download.account_pe02"))
            self.combo_account.setItemText(1, t("plm_download.account_pe01"))
            self.combo_account.setItemText(2, t("plm_download.account_pe03"))
            self.combo_account.setItemText(3, t("plm_download.account_pe04"))
        self.lbl_tc_account.setText(t("plm_download.lbl_tc_account"))
        self.chk_standardize.setText(t("plm_download.chk_standardize"))
        self.lbl_tc_std.setText(t("plm_download.lbl_tc_std"))
        self.plm_note.setText(t("plm_download.plm_note_html"))
        self.tab_config.setTabText(0, t("plm_download.tab_tc"))
        self.tab_config.setTabText(1, t("plm_download.tab_sap"))
        self.lbl_sap_plant.setText(t("plm_download.lbl_sap_plant"))
        try:
            curr_lang = get_i18n().current_language
            curr_plant = self.edit_sap_plant.text().strip()
            if curr_lang == "zh" and curr_plant == "2200":
                self.edit_sap_plant.setText("2100")
            elif curr_lang == "vi" and curr_plant == "2100":
                self.edit_sap_plant.setText("2200")
        except Exception:
            pass
        self.lbl_sap_usage.setText(t("plm_download.lbl_sap_usage"))
        self.lbl_sap_alt.setText(t("plm_download.lbl_sap_alt"))
        self.lbl_sap_date.setText(t("plm_download.lbl_sap_valid_date"))
        self.date_sap_valid.setDisplayFormat(get_date_display_format())
        self.chk_custom_dates.setText(t("plm_download.chk_custom_dates"))
        self.date_table.setHorizontalHeaderLabels([
            t("common.col_no"),
            t("plm_download.col_part"),
            t("plm_download.col_sap_date"),
        ])
        for row in range(self.date_table.rowCount()):
            dw = self.date_table.cellWidget(row, 2)
            if isinstance(dw, QDateEdit):
                dw.setDisplayFormat(get_date_display_format())
        self.sap_note.setText(t("plm_download.sap_note_html"))
        self.chk_sap_auto_logout.setText(t("plm_download.chk_sap_auto_logout"))
        self.dest_lbl.setText(t("plm_download.lbl_dest_dir"))
        self.btn_browse.setText(t("plm_download.btn_browse"))
        self.exec_group.setTitle(t("plm_download.group_log"))
        if self.progress_bar.value() == 0:
            self.lbl_status.setText(t("plm_download.status_ready"))
        self.btn_box.setTitle(t("plm_download.step3_title"))
        self.btn_both.setText(t("plm_download.btn_both"))
        self.btn_plm_only.setText(t("plm_download.btn_plm_only"))
        self.btn_sap_only.setText(t("plm_download.btn_sap_only"))
        if hasattr(self, "btn_send_log"):
            self.btn_send_log.setText(self._get_send_log_btn_text())
            self.btn_send_log.setToolTip(self._get_send_log_tooltip_text())
        self.btn_close.setText(t("common.close"))
        self._on_text_changed()
        self._update_smart_suggestion()
        self._update_backup_preview()

    # -------------------------------------------------------------------------
    # Helper & Event Handlers
    # -------------------------------------------------------------------------

    def _get_send_log_btn_text(self) -> str:
        return t("plm_download.btn_send_log")

    def _get_send_log_tooltip_text(self) -> str:
        return t("plm_download.tooltip_send_log")

    def _send_diagnostic_log_manual(self) -> None:
        """Manually upload current diagnostic log & worker output to shared LAN error_logs folder."""
        try:
            from src.core.error_telemetry import upload_diagnostic_report

            error_messages = []
            if getattr(self, "worker", None) is not None:
                try:
                    error_messages = list(getattr(self.worker, "error_messages", []) or [])
                except Exception:
                    pass

            res = upload_diagnostic_report(
                source="manual_user_report",
                summary=self.lbl_status.text() if hasattr(self, "lbl_status") else "User manual report",
                error_messages=error_messages,
                worker_log_text=self.log_box.toPlainText() if hasattr(self, "log_box") else "",
                extra_context={
                    "sap_plant": self.edit_sap_plant.text().strip() if hasattr(self, "edit_sap_plant") else "",
                    "sap_usage": self.edit_sap_usage.text().strip() if hasattr(self, "edit_sap_usage") else "",
                    "sap_alt": self.edit_sap_alt.text().strip() if hasattr(self, "edit_sap_alt") else "",
                    "dest_dir": str(self.dest_dir),
                    "parts": [it.part_number for it in getattr(self, "current_items", [])],
                },
            )
            inc_id = res.get("incident_id", "")
            remote_path = res.get("remote_txt_path") or res.get("local_txt_path") or ""
            if res.get("uploaded"):
                QMessageBox.information(
                    self,
                    t("plm_download.msg_log_uploaded_title"),
                    t("plm_download.msg_log_uploaded_body", inc_id=inc_id, path=remote_path),
                )
            else:
                QMessageBox.warning(
                    self,
                    t("plm_download.msg_log_saved_local_title"),
                    t(
                        "plm_download.msg_log_saved_local_body",
                        error=res.get("upload_error"),
                        inc_id=inc_id,
                        path=remote_path,
                    ),
                )
        except Exception as exc:
            QMessageBox.warning(
                self,
                t("plm_download.msg_log_error_title"),
                t("plm_download.msg_log_error_body", error=exc),
            )

    def _get_current_default_date(self) -> date:
        qdate = self.date_sap_valid.date()
        return date(qdate.year(), qdate.month(), qdate.day())

    def get_current_model_name(self) -> str:
        txt = self.combo_model.currentText().strip()
        if not txt or txt.startswith("--") or self.combo_model.currentIndex() == 0:
            return self._detected_model_name or self._initial_model or "Virgo"
        return txt

    def _update_backup_preview(self) -> None:
        if not hasattr(self, "lbl_backup_preview"):
            return

        # If on Auto mode and multiple distinct models detected, show breakdown
        if (
            self.combo_model.currentIndex() == 0
            and hasattr(self, "_detected_models_map")
            and self._detected_models_map
        ):
            distinct_models = list(dict.fromkeys(self._detected_models_map.values()))
            if len(distinct_models) > 1:
                slug_tags = [
                    f"backup_before_{re.sub(r'[^\w]+', '_', m.strip().lower()).strip('_')}_filter/"
                    for m in distinct_models
                ]
                preview_list = ", ".join(slug_tags)
                self.lbl_backup_preview.setText(
                    t("plm_download.backup_preview_multi_html", list=preview_list)
                )
                return

        model_name = self.get_current_model_name()
        model_slug = re.sub(r"[^\w]+", "_", model_name.strip().lower()).strip("_")
        bak_name = f"backup_before_{model_slug}_filter"
        self.lbl_backup_preview.setText(
            t("plm_download.backup_preview_single_html", name=bak_name)
        )

    def _on_model_selection_changed(self, index: int) -> None:
        self._update_backup_preview()
        model = self.get_current_model_name()
        if self._default_base_dir:
            model_fallback = self._default_base_dir / model
        elif SO_SANH_BASE_DIR.exists():
            model_fallback = SO_SANH_BASE_DIR / model
        else:
            model_fallback = Path(model)

        persisted = get_persisted_download_dir(
            model_name=model,
            fallback_dir=model_fallback,
            config_path=self._config_path,
        )
        self.dest_dir = persisted
        self.edit_dest.setText(str(self.dest_dir))
        self._update_smart_suggestion()

    def _open_scan_dialog(self) -> None:
        dlg = BOMScanDialog(
            parent=self,
            dest_dir=self.dest_dir,
            project_parts=self._project_parts,
            config_path=self._config_path,
            extra_roots=self._extra_workspace_roots,
            known_machine_dirs=self._known_machine_dirs,
        )
        if dlg.exec():
            chosen = dlg.get_selected_parts()
            if chosen:
                self.txt_parts.setPlainText("\n".join(chosen))

    def _update_smart_suggestion(self) -> None:
        if not hasattr(self, "banner_frame"):
            return

        if self._suggestion_dismissed:
            self.banner_frame.setVisible(False)
            return

        if not is_bom_scan_suggestion_enabled(self._config_path):
            self.banner_frame.setVisible(False)
            return

        if self.txt_parts.toPlainText().strip():
            self.banner_frame.setVisible(False)
            return

        scanned = scan_bom_directory(
            self.dest_dir,
            extra_parts=self._project_parts,
            extra_roots=self._extra_workspace_roots,
            known_machine_dirs=self._known_machine_dirs,
        )
        if not scanned:
            self.banner_frame.setVisible(False)
            return

        self._cached_scanned_parts = scanned
        total = len(scanned)
        missing_r3 = [p for p in scanned if p.needs_r3]
        missing_plm = [p for p in scanned if p.needs_plm]
        missing_both = [p for p in scanned if p.needs_both]
        model_name = self.get_current_model_name()

        if missing_both and not missing_r3 and not missing_plm:
            msg = t(
                "plm_download.banner_msg_new_folders_html",
                total=total,
                model=model_name,
                missing_both=len(missing_both),
            )
        elif missing_r3 and not missing_plm and not missing_both:
            msg = t(
                "plm_download.banner_msg_missing_r3_html",
                total=total,
                model=model_name,
                missing=len(missing_r3),
            )
        elif missing_plm and not missing_r3 and not missing_both:
            msg = t(
                "plm_download.banner_msg_missing_plm_html",
                total=total,
                model=model_name,
                missing=len(missing_plm),
            )
        elif missing_r3 or missing_plm or missing_both:
            msg = t(
                "plm_download.banner_msg_missing_both_html",
                total=total,
                missing_r3=len(missing_r3) + len(missing_both),
                missing_plm=len(missing_plm) + len(missing_both),
            )
        else:
            msg = t(
                "plm_download.banner_msg_complete_html",
                total=total,
                model=model_name,
            )

        self.lbl_banner_msg.setText(msg)
        self.btn_banner_missing_r3.setVisible(len(missing_r3) > 0)
        if len(missing_r3) > 0:
            self.btn_banner_missing_r3.setText(
                t("plm_download.btn_banner_missing_r3", count=len(missing_r3))
            )

        self.btn_banner_missing_plm.setVisible(len(missing_plm) > 0)
        if len(missing_plm) > 0:
            self.btn_banner_missing_plm.setText(
                t("plm_download.btn_banner_missing_plm", count=len(missing_plm))
            )

        if hasattr(self, "btn_banner_missing_both"):
            self.btn_banner_missing_both.setVisible(len(missing_both) > 0)
            if len(missing_both) > 0:
                self.btn_banner_missing_both.setText(
                    t("plm_download.btn_banner_missing_both", count=len(missing_both))
                )

        self.btn_banner_all.setText(t("plm_download.btn_banner_all", count=total))
        self.banner_frame.setVisible(True)

    def _on_banner_load_missing_r3(self) -> None:
        missing_r3 = [p.part_number for p in self._cached_scanned_parts if p.needs_r3]
        if missing_r3:
            self.txt_parts.setPlainText("\n".join(missing_r3))

    def _on_banner_load_missing_plm(self) -> None:
        missing_plm = [p.part_number for p in self._cached_scanned_parts if p.needs_plm]
        if missing_plm:
            self.txt_parts.setPlainText("\n".join(missing_plm))

    def _on_banner_load_missing_both(self) -> None:
        missing_both = [p.part_number for p in self._cached_scanned_parts if p.needs_both]
        if missing_both:
            self.txt_parts.setPlainText("\n".join(missing_both))

    def _on_banner_load_all(self) -> None:
        all_parts = [p.part_number for p in self._cached_scanned_parts]
        if all_parts:
            self.txt_parts.setPlainText("\n".join(all_parts))

    def _dismiss_smart_suggestion(self) -> None:
        self._suggestion_dismissed = True
        self.banner_frame.setVisible(False)

    def _on_text_changed(self) -> None:
        """Update counter, auto-detect model from machine dictionary, and sync date table."""
        self.current_items = parse_bom_items(self.txt_parts.toPlainText())
        count = len(self.current_items)

        if count == 0:
            self.lbl_count.setText(t("plm_download.lbl_count_zero"))
            self.lbl_count.setStyleSheet("color: #64748b; font-size: 12px;")
            self.lbl_model_badge.setVisible(False)
            self._detected_model_name = None
            self._detected_models_map = {}
            self._update_smart_suggestion()
        else:
            if hasattr(self, "banner_frame"):
                self.banner_frame.setVisible(False)
            self.lbl_count.setText(t("plm_download.lbl_count_valid", count=count))
            self.lbl_count.setStyleSheet("color: #16a34a; font-size: 12px; font-weight: bold;")

            # Auto-detect machine model using MachineDictService across all items
            detected_models_map: Dict[str, str] = {}
            model_counts: Dict[str, int] = {}
            detected_infos: Dict[str, Any] = {}

            for item in self.current_items:
                info = self._machine_dict.extract_and_lookup_material(item.part_number)
                if info and info.machine_name:
                    m_name = info.machine_name
                    detected_models_map[item.part_number] = m_name
                    model_counts[m_name] = model_counts.get(m_name, 0) + 1
                    if m_name not in detected_infos:
                        detected_infos[m_name] = info

            self._detected_models_map = detected_models_map
            distinct_models = list(model_counts.keys())

            if len(distinct_models) == 1:
                model_name = distinct_models[0]
                self._detected_model_name = model_name
                info = detected_infos[model_name]
                matched_codes = ", ".join(info.machine_codes) if info.machine_codes else ""
                badge_text = t("plm_download.badge_single_model", model=model_name)
                if count > 1:
                    badge_text += t("plm_download.badge_all_count_suffix", count=count)
                if matched_codes:
                    badge_text += t("plm_download.badge_codes_suffix", codes=matched_codes)

                self.lbl_model_badge.setText(badge_text)
                self.lbl_model_badge.setStyleSheet(
                    "color: #065f46; background-color: #d1fae5; padding: 3px 8px; "
                    "border-radius: 4px; border: 1px solid #a7f3d0; font-size: 11px;"
                )
                self.lbl_model_badge.setVisible(True)

                # If combo is on Auto, update backup preview and destination according to detected model
                if self.combo_model.currentIndex() == 0:
                    self._on_model_selection_changed(0)

            elif len(distinct_models) > 1:
                self._detected_model_name = distinct_models[0]
                parts_breakdown = ", ".join(
                    [t("plm_download.badge_multi_item", model=m, count=c) for m, c in model_counts.items()]
                )
                badge_text = t("plm_download.badge_multi_model", breakdown=parts_breakdown)
                self.lbl_model_badge.setText(badge_text)
                self.lbl_model_badge.setStyleSheet(
                    "color: #1e40af; background-color: #dbeafe; padding: 3px 8px; "
                    "border-radius: 4px; border: 1px solid #bfdbfe; font-size: 11px;"
                )
                self.lbl_model_badge.setVisible(True)

                if self.combo_model.currentIndex() == 0:
                    self._update_backup_preview()
            else:
                self._detected_model_name = None
                if self.combo_model.currentIndex() == 0:
                    self.lbl_model_badge.setText(t("plm_download.badge_unknown_model"))
                    self.lbl_model_badge.setStyleSheet(
                        "color: #92400e; background-color: #fef3c7; padding: 3px 8px; "
                        "border-radius: 4px; border: 1px solid #fde68a; font-size: 11px;"
                    )
                    self.lbl_model_badge.setVisible(True)

        self._update_backup_preview()

        # Synchronize table if currently visible
        if self.chk_custom_dates.isChecked():
            self._populate_date_table()

    def _on_standardize_toggled(self, checked: bool) -> None:
        """Enable or disable BolocBom pruning option when standardization is toggled."""
        if hasattr(self, "chk_apply_bolocbom"):
            self.chk_apply_bolocbom.setEnabled(checked)
            if not checked:
                self.chk_apply_bolocbom.setChecked(False)
            else:
                self.chk_apply_bolocbom.setChecked(True)

    def _on_toggle_custom_dates(self, checked: bool) -> None:
        """Toggle visibility of per-BOM date configuration table."""
        self.date_table.setVisible(checked)
        if checked:
            self._populate_date_table()

    def _on_default_date_changed(self, new_qdate: QDate) -> None:
        """Refresh default dates in table for items without custom dates."""
        if self.chk_custom_dates.isChecked():
            self._populate_date_table()

    def _populate_date_table(self) -> None:
        """Populate embedded date table with recognized items and date controls."""
        self.date_table.setRowCount(len(self.current_items))
        def_date = self._get_current_default_date()

        for row, itm in enumerate(self.current_items):
            # STT
            stt_item = QTableWidgetItem(str(row + 1))
            stt_item.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
            stt_item.setFlags(stt_item.flags() & ~Qt.ItemFlag.ItemIsEditable)
            self.date_table.setItem(row, 0, stt_item)

            # Part Number
            part_item = QTableWidgetItem(itm.part_number)
            part_item.setFont(QFont("Consolas", 10, QFont.Weight.Bold))
            part_item.setFlags(part_item.flags() & ~Qt.ItemFlag.ItemIsEditable)
            self.date_table.setItem(row, 1, part_item)

            # Date Edit widget inside cell
            date_widget = QDateEdit()
            date_widget.setDisplayFormat(get_date_display_format())
            date_widget.setCalendarPopup(True)
            active_dt = itm.custom_date or def_date
            date_widget.setDate(QDate(active_dt.year, active_dt.month, active_dt.day))
            self.date_table.setCellWidget(row, 2, date_widget)
        auto_fit_table_columns(self.date_table)

    def _get_effective_custom_dates(self) -> Dict[str, date]:
        """Retrieve custom dates from table if checkbox is checked."""
        dates_map: Dict[str, date] = {}
        if not self.chk_custom_dates.isChecked():
            # If not checked, but user pasted dates in text, respect them
            for itm in self.current_items:
                if itm.custom_date:
                    dates_map[itm.part_number] = itm.custom_date
            return dates_map

        for row in range(self.date_table.rowCount()):
            part_item = self.date_table.item(row, 1)
            date_widget = self.date_table.cellWidget(row, 2)
            if part_item and isinstance(date_widget, QDateEdit):
                part = part_item.text().strip()
                qd = date_widget.date()
                dates_map[part] = date(qd.year(), qd.month(), qd.day())
        return dates_map

    def _paste_clipboard(self) -> None:
        clipboard = QGuiApplication.clipboard()
        text = clipboard.text()
        if text:
            cursor = self.txt_parts.textCursor()
            cursor.insertText(text)

    def _clear_parts(self) -> None:
        self.txt_parts.clear()
        self._detected_model_name = None
        self._detected_models_map = {}
        self.combo_model.setCurrentIndex(0)

    def _browse_dest_dir(self) -> None:
        folder = QFileDialog.getExistingDirectory(
            self,
            t("plm_download.browse_dest_title"),
            self.edit_dest.text().strip() or str(self.dest_dir),
        )
        if folder:
            self.edit_dest.setText(folder)
            self.dest_dir = Path(folder)
            save_persisted_download_dir(
                self.get_current_model_name(),
                self.dest_dir,
                config_path=self._config_path,
            )

    def _on_dest_editing_finished(self) -> None:
        txt = self.edit_dest.text().strip()
        if txt:
            p = Path(txt)
            self.dest_dir = p
            try:
                if p.exists() and p.is_dir():
                    save_persisted_download_dir(
                        self.get_current_model_name(),
                        p,
                        config_path=self._config_path,
                    )
            except Exception:
                pass

    def _set_ui_busy(self, busy: bool) -> None:
        self.btn_both.setEnabled(not busy)
        self.btn_plm_only.setEnabled(not busy)
        self.btn_sap_only.setEnabled(not busy)
        self.btn_browse.setEnabled(not busy)
        self.btn_paste.setEnabled(not busy)
        self.btn_clear.setEnabled(not busy)
        if hasattr(self, "btn_scan"):
            self.btn_scan.setEnabled(not busy)
        if hasattr(self, "btn_sync_folders"):
            self.btn_sync_folders.setEnabled(not busy)
        self.chk_custom_dates.setEnabled(not busy)
        if hasattr(self, "chk_standardize"):
            self.chk_standardize.setEnabled(not busy)
        if hasattr(self, "chk_apply_bolocbom"):
            self.chk_apply_bolocbom.setEnabled(not busy and self.chk_standardize.isChecked())

    def _trigger_download(self, mode: str) -> None:
        """Validate input and trigger background worker thread with specified mode."""
        self.current_items = parse_bom_items(self.txt_parts.toPlainText())
        if not self.current_items:
            QMessageBox.warning(
                self,
                t("plm_download.msg_no_parts_title"),
                t("plm_download.msg_no_parts_body"),
            )
            return

        dest_path_str = self.edit_dest.text().strip()
        if not dest_path_str:
            QMessageBox.warning(
                self,
                t("plm_download.msg_no_dir_title"),
                t("plm_download.msg_no_dir_body"),
            )
            return

        self.dest_dir = Path(dest_path_str)
        try:
            self.dest_dir.mkdir(parents=True, exist_ok=True)
            save_persisted_download_dir(
                self.get_current_model_name(),
                self.dest_dir,
                config_path=self._config_path,
            )
        except Exception as exc:
            QMessageBox.critical(
                self,
                t("plm_download.msg_dir_error_title"),
                t("plm_download.msg_dir_error_body", error=sanitize_error_for_user(exc)),
            )
            return

        tc_account = self.combo_account.currentText().split(":")[0].strip()
        tc_auto_std = self.chk_standardize.isChecked()

        sap_plant = self.edit_sap_plant.text().strip() or "2200"
        sap_usage = self.edit_sap_usage.text().strip() or "pp01"
        sap_alt = self.edit_sap_alt.text().strip() or "01"
        sap_default_dt = self._get_current_default_date()
        custom_dates = self._get_effective_custom_dates()

        # Lock UI & Reset status styling to active
        self._set_ui_busy(True)
        self._download_start_time = time.time()
        self.log_box.clear()
        self.progress_bar.setValue(0)
        self.progress_bar.setFormat("0%")
        self.progress_bar.setStyleSheet("""
            QProgressBar {
                border: 1px solid #CBD5E1;
                border-radius: 4px;
                text-align: center;
                height: 14px;
                font-size: 10px;
                font-weight: bold;
                background-color: #F1F5F9;
                color: #1E293B;
            }
            QProgressBar::chunk {
                background-color: #2563EB;
                border-radius: 3px;
            }
        """)
        self.lbl_status.setStyleSheet("font-style: italic; color: #475569; font-size: 11px;")
        self.lbl_status.setText(t("plm_download.status_preparing", mode=mode))

        # Collect part -> model mapping
        if self.combo_model.currentIndex() > 0:
            selected_model = self.combo_model.currentText().strip()
            part_model_map = {item.part_number: selected_model for item in self.current_items}
        else:
            part_model_map = dict(getattr(self, "_detected_models_map", {}))
            for item in self.current_items:
                if item.part_number not in part_model_map:
                    info = self._machine_dict.extract_and_lookup_material(item.part_number)
                    if info and info.machine_name:
                        part_model_map[item.part_number] = info.machine_name

        # Clean up any previously running worker/thread before starting a new run
        self._clean_up_thread()

        # Start background worker
        self.thread = QThread()
        self.worker = UnifiedBOMDownloadWorker(
            items=self.current_items,
            mode=mode,
            tc_account=tc_account,
            tc_auto_standardize=tc_auto_std,
            sap_plant=sap_plant,
            sap_bom_usage=sap_usage,
            sap_alternative=sap_alt,
            sap_default_date=sap_default_dt,
            custom_dates_map=custom_dates,
            dest_dir=self.dest_dir,
            model_name=self.get_current_model_name(),
            sap_auto_logout=self.chk_sap_auto_logout.isChecked(),
            part_model_map=part_model_map,
            apply_bolocbom=self.chk_apply_bolocbom.isChecked() if hasattr(self, "chk_apply_bolocbom") else True,
            known_machine_dirs=self._known_machine_dirs,
            extra_workspace_roots=self._extra_workspace_roots,
        )
        self.worker.moveToThread(self.thread)

        self.thread.started.connect(self.worker.run)
        self.worker.progress.connect(self._on_progress)
        self.worker.log_message.connect(self._on_log)
        self.worker.finished.connect(self._on_finished)
        self.worker.finished.connect(self.thread.quit)
        self.thread.finished.connect(self._on_thread_finished)

        self.thread.start()

    def _on_progress(self, pct: int, msg: str) -> None:
        self.progress_bar.setValue(pct)
        rem_str = ""
        if hasattr(self, "_download_start_time") and 0 < pct < 100:
            elapsed = time.time() - self._download_start_time
            total_est = elapsed / (pct / 100.0)
            remaining = max(0, int(total_est - elapsed))
            rem_str = t("plm_download.progress_remaining_suffix", sec=remaining)
        self.progress_bar.setFormat(f"{pct}%{rem_str}")
        self.lbl_status.setText(
            t("plm_download.status_running", msg=msg, pct=pct, rem=rem_str)
        )

    def _on_log(self, text: str) -> None:
        self.log_box.append(text)
        self.log_box.moveCursor(QTextCursor.MoveOperation.End)

    def _on_finished(self, success: bool, msg: str) -> None:
        self._set_ui_busy(False)
        successful_ops = 1 if success else 0
        total_ops = 1
        error_messages = []
        sync_summary: Optional[BOMSyncSummary] = None
        if getattr(self, "worker", None) is not None:
            try:
                successful_ops = getattr(self.worker, "successful_ops", successful_ops)
                total_ops = getattr(self.worker, "total_ops", total_ops)
                error_messages = getattr(self.worker, "error_messages", error_messages)
                sync_summary = getattr(self.worker, "sync_summary", None)
            except RuntimeError:
                pass
        self.last_sync_summary = sync_summary

        # Automatically upload diagnostic telemetry report to shared LAN server whenever errors occur
        if successful_ops < total_ops or error_messages:
            try:
                from src.core.error_telemetry import upload_diagnostic_report_async

                upload_diagnostic_report_async(
                    source="bom_download_auto",
                    summary=msg,
                    error_messages=list(error_messages or []),
                    worker_log_text=self.log_box.toPlainText() if hasattr(self, "log_box") else "",
                    extra_context={
                        "successful_ops": successful_ops,
                        "total_ops": total_ops,
                        "sap_plant": self.edit_sap_plant.text().strip() if hasattr(self, "edit_sap_plant") else "",
                        "sap_usage": self.edit_sap_usage.text().strip() if hasattr(self, "edit_sap_usage") else "",
                        "sap_alt": self.edit_sap_alt.text().strip() if hasattr(self, "edit_sap_alt") else "",
                        "dest_dir": str(self.dest_dir),
                        "parts": [it.part_number for it in getattr(self, "current_items", [])],
                    },
                )
                if hasattr(self, "log_box"):
                    self.log_box.append(
                        "   [Telemetry] Diagnostic error log automatically queued for upload to shared server (00_KDTVN Common)."
                    )
            except Exception:
                pass

        if successful_ops == 0:
            # 1. Total Failure (Red)
            self.progress_bar.setStyleSheet("""
                QProgressBar {
                    border: 1px solid #DC2626;
                    border-radius: 4px;
                    text-align: center;
                    height: 14px;
                    font-size: 10px;
                    font-weight: bold;
                    background-color: #FEF2F2;
                    color: #991B1B;
                }
                QProgressBar::chunk {
                    background-color: #EF4444;
                    border-radius: 3px;
                }
            """)
            self.progress_bar.setFormat(t("plm_download.progress_fmt_failed"))
            self.lbl_status.setStyleSheet("color: #DC2626; font-weight: bold; font-size: 11px;")
            self.lbl_status.setText(
                t("plm_download.status_failed", total=total_ops)
            )

            err_text = (
                "\n".join(f"• {e}" for e in error_messages[:5])
                if error_messages
                else t("plm_download.err_default_connect_failed")
            )
            QMessageBox.critical(
                self,
                t("plm_download.msg_failed_title"),
                t(
                    "plm_download.msg_failed_body",
                    total=total_ops,
                    msg=msg,
                    errors=err_text,
                ),
            )
        elif successful_ops < total_ops:
            # 2. Partial Success (Amber/Orange)
            self.progress_bar.setStyleSheet("""
                QProgressBar {
                    border: 1px solid #D97706;
                    border-radius: 4px;
                    text-align: center;
                    height: 14px;
                    font-size: 10px;
                    font-weight: bold;
                    background-color: #FFFBEB;
                    color: #92400E;
                }
                QProgressBar::chunk {
                    background-color: #F59E0B;
                    border-radius: 3px;
                }
            """)
            self.progress_bar.setFormat(
                t("plm_download.progress_fmt_partial", success=successful_ops, total=total_ops)
            )
            self.lbl_status.setStyleSheet("color: #D97706; font-weight: bold; font-size: 11px;")
            self.lbl_status.setText(
                t("plm_download.status_partial", success=successful_ops, total=total_ops)
            )

            err_text = "\n".join(f"• {e}" for e in error_messages[:5]) if error_messages else ""
            err_suffix = t("plm_download.msg_partial_err_suffix", errors=err_text) if err_text else ""
            QMessageBox.warning(
                self,
                t("plm_download.msg_partial_title"),
                t(
                    "plm_download.msg_partial_body",
                    success=successful_ops,
                    total=total_ops,
                    msg=msg,
                    err_suffix=err_suffix,
                ),
            )
        else:
            # 3. Full Success (Green)
            self.progress_bar.setStyleSheet("""
                QProgressBar {
                    border: 1px solid #059669;
                    border-radius: 4px;
                    text-align: center;
                    height: 14px;
                    font-size: 10px;
                    font-weight: bold;
                    background-color: #F0FDF4;
                    color: #065F46;
                }
                QProgressBar::chunk {
                    background-color: #10B981;
                    border-radius: 3px;
                }
            """)
            self.progress_bar.setFormat(
                t("plm_download.progress_fmt_complete", total=total_ops)
            )
            self.lbl_status.setStyleSheet("color: #059669; font-weight: bold; font-size: 11px;")
            self.lbl_status.setText(
                t("plm_download.status_complete", total=total_ops)
            )
            QMessageBox.information(
                self,
                t("plm_download.msg_complete_title"),
                t("plm_download.msg_complete_body", msg=msg),
            )

        self._update_smart_suggestion()
        if sync_summary and sync_summary.inheritance_update_targets:
            self._prompt_bom_inheritance_update(sync_summary)

    def _on_sync_loose_files_clicked(self) -> None:
        """1-Click Sync: Route loose PLM_*/R3_* files from a chosen folder into workspace <PartCode> folders."""
        start_dir = self.edit_dest.text().strip() or str(self.dest_dir)
        chosen = QFileDialog.getExistingDirectory(
            self,
            t("plm_download.sync_pick_source_title"),
            start_dir,
        )
        if not chosen:
            return

        source_dir = Path(chosen)
        roots: List[Path] = []
        dest_txt = self.edit_dest.text().strip()
        if dest_txt:
            self.dest_dir = Path(dest_txt)
        if self.dest_dir:
            roots.append(self.dest_dir)
        for r in self._extra_workspace_roots:
            if r and r not in roots:
                roots.append(r)
        if source_dir not in roots:
            roots.append(source_dir)

        router = BOMWorkspaceRouter(max_depth=4)
        summary = router.sync_loose_files_in_directory(
            source_dir=source_dir,
            workspace_roots=roots,
            known_machine_dirs=self._known_machine_dirs,
            remove_outer_source=True,
        )
        self.last_sync_summary = summary

        if hasattr(self, "log_box"):
            self.log_box.append(t("plm_download.sync_log_banner", path=source_dir))
            for act in summary.actions:
                if act.status in ("routed", "updated", "already_in_place") and act.target_dir is not None:
                    fname = act.target_file.name if act.target_file else act.source_file.name
                    self.log_box.append(
                        t("plm_download.worker_log_route_placed", folder=act.target_dir.name, filename=fname)
                    )
                    if act.archived_files:
                        arch = ", ".join(p.name for p in act.archived_files)
                        self.log_box.append(
                            t("plm_download.worker_log_route_archived", folder=act.target_dir.name, archived=arch)
                        )
                elif act.status == "unmatched":
                    self.log_box.append(
                        t(
                            "plm_download.worker_log_route_unmatched",
                            part=act.part_code or "?",
                            filename=act.source_file.name,
                        )
                    )
                elif act.status == "error":
                    self.log_box.append(
                        t(
                            "plm_download.worker_log_route_error",
                            part=act.part_code or "?",
                            error=act.message,
                        )
                    )

        self._update_smart_suggestion()

        if not summary.actions:
            QMessageBox.information(
                self,
                t("plm_download.sync_result_title"),
                t("plm_download.sync_result_empty", path=source_dir),
            )
            return

        QMessageBox.information(
            self,
            t("plm_download.sync_result_title"),
            t(
                "plm_download.sync_result_body",
                placed=summary.placed_count,
                archived=len(summary.archived),
                unmatched=summary.unmatched_count,
                errors=len(summary.errors),
            ),
        )

        if summary.inheritance_update_targets:
            self._prompt_bom_inheritance_update(summary)

    def _prompt_bom_inheritance_update(self, summary: BOMSyncSummary) -> None:
        """Alert engineer when updated PLM/R3 landed in folders that already have BOM_<Part>.xlsx."""
        seen_dirs: Dict[str, BOMRouteAction] = {}
        for act in summary.inheritance_update_targets:
            if act.target_dir is not None:
                key = str(act.target_dir.resolve()).lower()
                seen_dirs[key] = act

        if not seen_dirs:
            return

        unique_actions = list(seen_dirs.values())
        part_lines = "\n".join(
            f"• {act.part_code}: {(act.existing_bom_output.name if act.existing_bom_output else act.target_dir.name)}"
            for act in unique_actions[:8]
        )
        if len(unique_actions) > 8:
            part_lines += f"\n... (+{len(unique_actions) - 8})"

        msg_box = QMessageBox(self)
        msg_box.setIcon(QMessageBox.Icon.Warning)
        msg_box.setWindowTitle(t("plm_download.inheritance_prompt_title"))
        msg_box.setText(
            t(
                "plm_download.inheritance_prompt_body",
                count=len(unique_actions),
                parts=part_lines,
            )
        )
        btn_open = msg_box.addButton(
            t("plm_download.btn_open_bom_update"),
            QMessageBox.ButtonRole.AcceptRole,
        )
        msg_box.addButton(t("plm_download.btn_later"), QMessageBox.ButtonRole.RejectRole)
        msg_box.exec()

        if msg_box.clickedButton() == btn_open:
            from src.gui.bom_update_dialog import BOMUpdateDialog

            for act in unique_actions:
                dlg = BOMUpdateDialog(
                    parent=self,
                    initial_dir=act.target_dir,
                    initial_bom_file=act.existing_bom_output,
                )
                dlg.exec()


# Backwards compatibility alias
BOMDownloadDialog = PLMDownloadDialog
