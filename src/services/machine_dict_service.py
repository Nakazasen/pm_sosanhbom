"""Machine dictionary and 2-way sync service with file_loaimay_nhommail.xlsx."""

from __future__ import annotations

import json
import logging
import os
import re
import shutil
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Dict, List, Optional

import openpyxl

from src.core.path_utils import (
    get_app_base_dir,
    is_unc_path,
    is_unc_path_accessible,
    resolve_accessible_unc_path,
    safe_exists,
)

logger = logging.getLogger(__name__)

DEFAULT_DICT_PATH = (
    r"\\fstvn01.kdtvn.local\Data\00_KDTVN Common(KDTVN共通)\⑤Production Engineering(製造技術)"
    r"\Hang muc can luu\Vinh\Pm_sosanhBOM\file_loaimay_nhommail.xlsx"
)


@dataclass
class MachineInfo:
    """Represents machine mapping information from Excel dictionary."""

    machine_name: str           # Cột A: Tên máy (ví dụ: 6th A3, Virgo, Iris 2024...)
    variant: str = ""           # Cột B: Kiểu (ví dụ: Thường, 6th A3S, PRT, MFP...)
    brand_segment: str = ""     # Cột C: Thương hiệu/Phân khúc (ví dụ: KDC, OEM, H, L...)
    machine_codes: list[str] = field(default_factory=list)  # Cột D: Danh sách mã máy 4 ký tự
    specs: str = ""             # Cột E: Thông số kỹ thuật (ví dụ: 250, 500, 40/50/60/70...)
    row_index: int = -1         # 1-indexed row number in Master sheet


@dataclass
class EmailGroupInfo:
    """Represents mail distribution groups from Excel dictionary."""

    group_label: str    # ví dụ: To, CC1(nhóm cơ 1), CC2(nhóm cơ 2)...
    email_string: str   # ví dụ: KDTVN-Production Engineering_Mecha 1(Local) <...>
    clean_email: str    # ví dụ: KDTVN-ProductionEngineering_Mecha1_Local_@kdcf.onmicrosoft.com


class MachineDictService:
    """Service to load, cache, lookup, and write-back machine types and email groups."""

    _UNIT_KIT_PREFIXES: tuple[str, ...] = ("TV", "3V", "31", "T1")

    def __init__(self, excel_path: str | Path | None = None) -> None:
        if excel_path:
            self.excel_path = Path(excel_path)
        else:
            # Check settings.json for configured templates.dict_path
            configured_path: Optional[Path] = None
            try:
                cfg_path = self._get_local_settings_path()
                if safe_exists(cfg_path):
                    with open(cfg_path, "r", encoding="utf-8") as f:
                        cfg = json.load(f)
                    p = cfg.get("templates", {}).get("dict_path", "").strip()
                    if p:
                        configured_path = Path(p)
            except Exception:
                pass
            self.excel_path = configured_path or Path(DEFAULT_DICT_PATH)

        self._machines: list[MachineInfo] = []
        self._code_to_machine: dict[str, MachineInfo] = {}
        self._code_to_machines: dict[str, list[MachineInfo]] = {}
        self._code3_to_machines: dict[str, list[MachineInfo]] = {}
        self._email_groups: dict[str, EmailGroupInfo] = {}
        self._is_loaded = False
        self._is_custom_path = excel_path is not None

    def _merge_custom_codes_from_settings(self, machines: list[MachineInfo]) -> list[MachineInfo]:
        """Overlay offline custom_model_codes from local settings.json onto loaded machine records."""
        cfg_path = self._get_local_settings_path()
        if not safe_exists(cfg_path):
            return machines
        try:
            with open(cfg_path, "r", encoding="utf-8") as f:
                cfg = json.load(f)
            custom_map = cfg.get("custom_model_codes")
            if not isinstance(custom_map, dict) or not custom_map:
                return machines
            by_key: dict[str, MachineInfo] = {
                re.sub(r"\s+", "", (m.machine_name or "").strip()).lower(): m
                for m in machines
            }
            for raw_model, raw_codes in custom_map.items():
                clean_m = re.sub(r"\s+", "", str(raw_model or "").strip())
                if not clean_m or not isinstance(raw_codes, list):
                    continue
                codes_clean = [str(c).strip().upper() for c in raw_codes if str(c or "").strip()]
                if not codes_clean:
                    continue
                m_key = clean_m.lower()
                if m_key in by_key:
                    existing = by_key[m_key]
                    ex_set = {c.strip().upper() for c in existing.machine_codes}
                    for code in codes_clean:
                        if code not in ex_set:
                            existing.machine_codes.append(code)
                            ex_set.add(code)
                else:
                    new_info = MachineInfo(
                        machine_name=clean_m,
                        machine_codes=list(dict.fromkeys(codes_clean)),
                    )
                    machines.append(new_info)
                    by_key[m_key] = new_info
        except Exception as exc:
            logger.debug("Could not merge custom_model_codes from %s: %s", cfg_path, exc)
        return machines

    def _merge_custom_code_in_memory(
        self,
        clean_m: str,
        cleaned_code: str,
        *,
        variant: str = "",
        brand_segment: str = "",
        specs: str = "",
    ) -> None:
        # Immediately add (clean_m, cleaned_code) to in-memory indices for offline lookups
        machines = list(self._machines)
        m_key = clean_m.lower()
        target = next(
            (m for m in machines if re.sub(r"\s+", "", (m.machine_name or "").strip()).lower() == m_key),
            None,
        )
        if target is not None:
            if cleaned_code not in {c.strip().upper() for c in target.machine_codes}:
                target.machine_codes.append(cleaned_code)
        else:
            machines.append(
                MachineInfo(
                    machine_name=clean_m,
                    variant=variant,
                    brand_segment=brand_segment,
                    machine_codes=[cleaned_code],
                    specs=specs,
                )
            )
        self._rebuild_indices(machines, include_local_custom=False)
        self._is_loaded = True

    def _rebuild_indices(self, machines: list[MachineInfo], *, include_local_custom: bool = True) -> None:
        """Build 4-char exact and 3-char series lookup indices without silent collision overwrites."""
        if include_local_custom:
            machines = self._merge_custom_codes_from_settings(list(machines))
        code_to_machines: dict[str, list[MachineInfo]] = {}
        code3_to_machines: dict[str, list[MachineInfo]] = {}
        code_to_machine: dict[str, MachineInfo] = {}

        def _append_unique_model(bucket: list[MachineInfo], candidate: MachineInfo) -> None:
            cand_key = re.sub(r"\s+", "", (candidate.machine_name or "").strip()).lower()
            for existing in bucket:
                ex_key = re.sub(r"\s+", "", (existing.machine_name or "").strip()).lower()
                if ex_key == cand_key:
                    return
            bucket.append(candidate)

        for info in machines:
            for raw_code in info.machine_codes:
                code = raw_code.strip().upper()
                if not code:
                    continue
                _append_unique_model(code_to_machines.setdefault(code, []), info)
                if len(code) == 4:
                    code3 = code[1:]
                    _append_unique_model(code3_to_machines.setdefault(code3, []), info)

        for code, cands in code_to_machines.items():
            if len(cands) == 1:
                code_to_machine[code] = cands[0]
            elif len(cands) > 1:
                logger.warning(
                    "Ambiguous machine code '%s' maps to multiple models (%s); using fail-closed resolution unless disambiguated by hint_path.",
                    code,
                    ", ".join(m.machine_name for m in cands),
                )

        self._machines = machines
        self._code_to_machine = code_to_machine
        self._code_to_machines = code_to_machines
        self._code3_to_machines = code3_to_machines

    @staticmethod
    def _disambiguate_by_hint_path(
        candidates: list[MachineInfo],
        hint_path: str | Path | None,
    ) -> Optional[MachineInfo]:
        """Disambiguate conflicting model candidates strictly when hint_path uniquely names one."""
        if not candidates or not hint_path:
            return None

        hint_str = str(hint_path).replace("\\", "/")
        segments = [re.sub(r"[^a-z0-9]", "", seg.lower()) for seg in Path(hint_path).parts if seg]

        best_score = 0
        best_cands: list[MachineInfo] = []
        for cand in candidates:
            m_name = (cand.machine_name or "").strip()
            norm_model = re.sub(r"[^a-z0-9]", "", m_name.lower())
            if not norm_model:
                continue

            score = 0
            if any(seg == norm_model for seg in segments):
                score = 3
            elif re.search(rf"(?<![a-zA-Z0-9]){re.escape(m_name)}(?![a-zA-Z0-9])", hint_str, re.IGNORECASE):
                score = 2
            elif len(norm_model) >= 4 and any(norm_model in seg for seg in segments):
                score = 1

            if score > best_score:
                best_score = score
                best_cands = [cand]
            elif score == best_score and score > 0:
                best_cands.append(cand)

        if best_score > 0 and len(best_cands) == 1:
            return best_cands[0]
        return None

    @classmethod
    def _resolve_candidates(
        cls,
        candidates: Optional[list[MachineInfo]],
        hint_path: str | Path | None = None,
    ) -> Optional[MachineInfo]:
        """Resolve candidate list fail-closed: return unique match or hint_path tie-break, else None."""
        if not candidates:
            return None
        if len(candidates) == 1:
            return candidates[0]
        return cls._disambiguate_by_hint_path(candidates, hint_path)

    def _load_from_json(self) -> bool:
        """Attempt to load machine dictionary from local JSON cache."""
        base_dir = Path(__file__).resolve().parent
        json_candidates = [
            Path("config/loaimay_cache.json"),
            Path("../config/loaimay_cache.json"),
            base_dir.parent.parent / "config" / "loaimay_cache.json",
            base_dir.parent / "config" / "loaimay_cache.json",
            Path("scratch/loaimay_data.json"),
        ]
        for jcand in json_candidates:
            if safe_exists(jcand):
                try:
                    with open(jcand, "r", encoding="utf-8") as f:
                        jdata = json.load(f)
                    master_rows = jdata.get("Master", [])
                    machines = []
                    email_groups = {}
                    for r_idx, row in enumerate(master_rows[1:], start=2):
                        col_a = row[0] if len(row) > 0 else None
                        col_b = row[1] if len(row) > 1 else None
                        col_c = row[2] if len(row) > 2 else None
                        col_d = row[3] if len(row) > 3 else None
                        col_e = row[4] if len(row) > 4 else None
                        col_f = row[5] if len(row) > 5 else None
                        col_g = row[6] if len(row) > 6 else None

                        if col_f and col_g:
                            label = str(col_f).strip()
                            raw_email = str(col_g).strip()
                            match = re.search(r"<([^>]+)>", raw_email)
                            clean_email = match.group(1).strip() if match else raw_email
                            email_groups[label] = EmailGroupInfo(
                                group_label=label,
                                email_string=raw_email,
                                clean_email=clean_email,
                            )

                        if col_a or col_d:
                            raw_name = str(col_a).strip() if col_a else ""
                            machine_name = re.sub(r"\s+", "", raw_name)
                            variant = str(col_b).strip() if col_b else ""
                            brand_segment = str(col_c).strip() if col_c else ""
                            raw_codes = str(col_d).strip() if col_d else ""
                            specs = str(col_e).strip() if col_e else ""
                            codes = [c.strip().upper() for c in raw_codes.split(";") if c.strip()]
                            info = MachineInfo(
                                machine_name=machine_name,
                                variant=variant,
                                brand_segment=brand_segment,
                                machine_codes=codes,
                                specs=specs,
                                row_index=r_idx,
                            )
                            machines.append(info)

                    self._rebuild_indices(machines)
                    self._email_groups = email_groups
                    self._is_loaded = True

                    # Check settings.json override for email_groups
                    cfg_path = self._get_local_settings_path()
                    if safe_exists(cfg_path):
                        try:
                            with open(cfg_path, "r", encoding="utf-8") as f:
                                cfg = json.load(f)
                            custom_eg = cfg.get("email_groups")
                            if isinstance(custom_eg, dict):
                                for label, raw_email in custom_eg.items():
                                    match = re.search(r"<([^>]+)>", str(raw_email))
                                    clean_email = match.group(1).strip() if match else str(raw_email).strip()
                                    self._email_groups[str(label).strip()] = EmailGroupInfo(
                                        group_label=str(label).strip(),
                                        email_string=str(raw_email).strip(),
                                        clean_email=clean_email,
                                    )
                        except Exception:
                            pass

                    logger.debug("Loaded %d machines from JSON cache %s", len(machines), jcand)
                    return True
                except Exception as exc:
                    logger.error("Failed loading JSON cache %s: %s", jcand, exc)

        return False

    def load(self, force_reload: bool = False) -> bool:
        """Load and parse the Master sheet from local JSON cache or file_loaimay_nhommail.xlsx."""
        if self._is_loaded and not force_reload:
            return True

        # Fast path: load from local JSON cache first unless explicitly forced to reload from Excel or custom path is set
        if not force_reload and not self._is_custom_path:
            if self._load_from_json():
                return True

        target_path: Optional[Path] = None
        try:
            if is_unc_path(self.excel_path):
                resolved_excel = resolve_accessible_unc_path(self.excel_path, timeout=0.3)
                if resolved_excel and safe_exists(resolved_excel):
                    target_path = Path(resolved_excel)
            elif is_unc_path_accessible(self.excel_path.parent, timeout=0.3) and safe_exists(self.excel_path):
                target_path = self.excel_path
        except Exception:
            target_path = None

        if not target_path:
            # Check candidate fallback paths anchored to app_install_dir
            app_dir = get_app_base_dir()
            candidates = [
                app_dir / "file_loaimay_nhommail.xlsx",
                app_dir / "data" / "file_loaimay_nhommail.xlsx",
                app_dir / "config" / "file_loaimay_nhommail.xlsx",
                app_dir.parent / "config" / "file_loaimay_nhommail.xlsx",
            ]
            for cand in candidates:
                if safe_exists(cand):
                    target_path = cand
                    break

        if target_path and safe_exists(target_path):
            wb = None
            try:
                wb = openpyxl.load_workbook(str(target_path), data_only=True)
                sheet_name = "Master" if "Master" in wb.sheetnames else wb.sheetnames[0]
                ws = wb[sheet_name]

                machines: list[MachineInfo] = []
                email_groups: dict[str, EmailGroupInfo] = {}

                # Read rows starting from row 2 (skipping header)
                for r_idx in range(2, ws.max_row + 1):
                    col_a = ws.cell(row=r_idx, column=1).value
                    col_b = ws.cell(row=r_idx, column=2).value
                    col_c = ws.cell(row=r_idx, column=3).value
                    col_d = ws.cell(row=r_idx, column=4).value
                    col_e = ws.cell(row=r_idx, column=5).value
                    col_f = ws.cell(row=r_idx, column=6).value
                    col_g = ws.cell(row=r_idx, column=7).value

                    # Parse Email groups (Cols F & G)
                    if col_f and col_g:
                        label = str(col_f).strip()
                        raw_email = str(col_g).strip()
                        match = re.search(r"<([^>]+)>", raw_email)
                        clean_email = match.group(1).strip() if match else raw_email
                        email_groups[label] = EmailGroupInfo(
                            group_label=label,
                            email_string=raw_email,
                            clean_email=clean_email,
                        )

                    # Parse Machine Info (Cols A - E)
                    if col_a or col_d:
                        raw_name = str(col_a).strip() if col_a else ""
                        machine_name = re.sub(r"\s+", "", raw_name)
                        variant = str(col_b).strip() if col_b else ""
                        brand_segment = str(col_c).strip() if col_c else ""
                        raw_codes = str(col_d).strip() if col_d else ""
                        specs = str(col_e).strip() if col_e else ""

                        codes = [c.strip().upper() for c in raw_codes.split(";") if c.strip()]

                        info = MachineInfo(
                            machine_name=machine_name,
                            variant=variant,
                            brand_segment=brand_segment,
                            machine_codes=codes,
                            specs=specs,
                            row_index=r_idx,
                        )
                        machines.append(info)

                if not self._is_custom_path:
                    self._sync_cache_from_workbook(ws)

                self._rebuild_indices(machines)
                self._email_groups = email_groups
                self._is_loaded = True
                logger.info("Loaded %d machines and %d email groups from %s", len(machines), len(email_groups), target_path)
                return True
            except Exception as exc:
                logger.error("Failed to load machine dictionary from %s: %s", target_path, exc)
            finally:
                if wb is not None:
                    try:
                        wb.close()
                    except Exception:
                        pass

        # Fallback to JSON cache if available
        if not self._is_custom_path and self._load_from_json():
            return True

        # Even if both Excel and JSON cache are absent, load offline custom_model_codes from settings.json
        offline_machines = self._merge_custom_codes_from_settings([])
        if offline_machines:
            self._rebuild_indices(offline_machines, include_local_custom=False)
            self._is_loaded = True
            return True

        logger.warning("Machine dictionary file does not exist: %s and no local cache found", self.excel_path)
        return False

    def _sync_cache_from_workbook(self, ws: Any) -> None:
        """Update local loaimay_cache.json so fast loading has latest Excel state."""
        try:
            master_rows: list[list[Any]] = [
                ["Tên máy", "Kiểu", "Thương hiệu", "Mã máy", "Thông số kĩ thuật", None, None]
            ]
            for r_idx in range(2, ws.max_row + 1):
                row = [ws.cell(row=r_idx, column=c).value for c in range(1, 8)]
                if any(v is not None and str(v).strip() != "" for v in row):
                    master_rows.append(row)

            cdata = {"Master": master_rows}
            cache_paths = [
                Path("config/loaimay_cache.json"),
                Path("../config/loaimay_cache.json"),
                self._get_local_settings_path().parent / "loaimay_cache.json",
            ]
            for cp in cache_paths:
                try:
                    cp.parent.mkdir(parents=True, exist_ok=True)
                    with open(cp, "w", encoding="utf-8") as f:
                        json.dump(cdata, f, indent=2, ensure_ascii=False)
                    logger.debug("Synchronized Excel data into JSON cache %s", cp)
                except Exception as e:
                    logger.debug("Could not write cache %s: %s", cp, e)
        except Exception as exc:
            logger.warning("Could not sync Excel to JSON cache: %s", exc)

    def reload_from_excel(self) -> tuple[bool, str]:
        """Force reloading dictionary directly from Excel file and update local JSON cache."""
        self._is_loaded = False
        success = self.load(force_reload=True)
        if success:
            model_count = len(self.get_model_names())
            email_count = len(self.get_all_email_groups())
            msg = f"Đã nạp lại thành công từ điển: {model_count} model máy và {email_count} nhóm mail từ file Excel Master!"
            return True, msg
        return False, f"Không thể tải lại từ điển từ file Excel tại:\n{self.excel_path}\n\nVui lòng kiểm tra file có đang mở độc quyền hoặc đường dẫn có hợp lệ."

    def lookup_machine_code(
        self,
        code_4char: str,
        hint_path: str | Path | None = None,
    ) -> Optional[MachineInfo]:
        """Lookup by 4-character machine code (e.g. '0C0T', '02Y4'). Fail-closed on collisions."""
        if not self._is_loaded:
            self.load()
        cleaned = code_4char.strip().upper()
        if cleaned in self._code_to_machines:
            return self._resolve_candidates(self._code_to_machines[cleaned], hint_path)
        return self._code_to_machine.get(cleaned)

    def get_model_for_machine_code(
        self,
        machine_code: str,
        fallback_model: str = "",
        hint_path: str | Path | None = None,
    ) -> str:
        """Resolve machine code (e.g. '110C103NL0', 'T10C0TZUS0', 'TVC0LM2520', '0C10') to canonical model name."""
        if not self._is_loaded:
            self.load()
        cleaned = machine_code.strip().upper()
        # 1. Try direct extract (Strategy 1 -> Strategy 2 -> Strategy 3)
        info = self.extract_and_lookup_material(cleaned, hint_path=hint_path)
        if info and info.machine_name:
            return re.sub(r"\s+", "", info.machine_name.strip())
        # 2. Try 4-char lookup
        if len(cleaned) == 4:
            info = self.lookup_machine_code(cleaned, hint_path=hint_path)
            if info and info.machine_name:
                return re.sub(r"\s+", "", info.machine_name.strip())
        # 3. Try slicing chars 2..6
        if len(cleaned) >= 6:
            code_4 = cleaned[2:6]
            info = self.lookup_machine_code(code_4, hint_path=hint_path)
            if info and info.machine_name:
                return re.sub(r"\s+", "", info.machine_name.strip())
        return fallback_model

    def extract_and_lookup_material(
        self,
        material_code: str,
        hint_path: str | Path | None = None,
    ) -> Optional[MachineInfo]:
        """Extract machine model family from material/unit code.

        Resolution order (strictly for model-family routing & BolocBom selection):
        1. Exact anchored 4-char code at [2:6], [0:4], or [1:5] (e.g. 'T10C0TZUS0' -> '0C0T',
           '11C2KA2US0' -> 'C2KA', 'TV3YH12345' -> 'TV3Y', '3V3YH12345' -> 'V3YH').
        2. Unit/Kit/RPS anchored 3-char series fallback: if len >= 8 and prefix in ('TV', '3V', '31', 'T1'),
           check '0' + clean_mat[2:5] (e.g. 'TVC0LM2520' -> '0C0L' -> 'Spica',
           'TVC17Z1210' -> '0C17' -> 'LeoMFP'), accepting only conflict-free matches
           (or uniquely disambiguated via hint_path). Runs before unanchored substring
           matching so serial-tail digits/letters (e.g. '31C0L02Z10') cannot hijack the series.
        3. Unanchored exact substring fallback across known codes for freeform strings,
           prioritizing longer & non-'0'-prefixed codes before '0...'-prefixed codes.
        """
        if not self._is_loaded:
            self.load()

        clean_mat = (material_code or "").strip().upper()
        if not clean_mat:
            return None

        all_codes = self._code_to_machines or {k: [v] for k, v in self._code_to_machine.items()}

        # Strategy 1: Exact anchored 4-char code at [2:6], [3:7] (for 110/120/T10/T20 + 0xxx), [0:4], or [1:5]
        anchored_candidates: list[str] = []
        if len(clean_mat) >= 6:
            anchored_candidates.append(clean_mat[2:6])
        if len(clean_mat) >= 7 and clean_mat[:3] in ("110", "120", "T10", "T20"):
            anchored_candidates.append(clean_mat[3:7])
        if len(clean_mat) >= 4:
            anchored_candidates.append(clean_mat[:4])
        if len(clean_mat) >= 5:
            anchored_candidates.append(clean_mat[1:5])

        for candidate_4char in anchored_candidates:
            if candidate_4char in all_codes:
                return self._resolve_candidates(all_codes[candidate_4char], hint_path)

        # Strategy 2: Unit/Kit/RPS anchored 3-char series (TV/3V/31/T1 + [2:5] -> '0' + code3)
        if len(clean_mat) >= 8 and clean_mat[:2] in self._UNIT_KIT_PREFIXES:
            code3 = clean_mat[2:5]
            prefixed_code = f"0{code3}"
            if prefixed_code in self._code_to_machines or prefixed_code in self._code_to_machine:
                cands = self._code3_to_machines.get(code3)
                if not cands:
                    cands = self._code_to_machines.get(prefixed_code)
                if not cands and prefixed_code in self._code_to_machine:
                    cands = [self._code_to_machine[prefixed_code]]
                return self._resolve_candidates(cands, hint_path)

        # Strategy 3: Unanchored substring fallback strictly for freeform labels —
        # NEVER match arbitrary substrings inside structured Kyocera machine/unit codes
        # (e.g. 110C990C0V, T10Z9902Y4) which must fail closed when their anchored prefix is unregistered.
        if re.match(r"^(?:110|120|T10|T20|3V|TV|31|T1)[A-Z0-9]{7,}$", clean_mat):
            return None

        ordered_codes = sorted(all_codes.keys(), key=lambda c: (-len(c), c.startswith("0"), c))
        saw_ambiguous_exact = False
        for code in ordered_codes:
            if code in clean_mat:
                resolved = self._resolve_candidates(all_codes[code], hint_path)
                if resolved is not None:
                    return resolved
                saw_ambiguous_exact = True
        if saw_ambiguous_exact:
            return None

        return None

    def get_all_machines(self) -> list[MachineInfo]:
        """Return all loaded machines."""
        if not self._is_loaded:
            self.load()
        return list(self._machines)

    def get_all_email_groups(self) -> dict[str, EmailGroupInfo]:
        """Return all email groups."""
        if not self._is_loaded:
            self.load()
        return dict(self._email_groups)

    def update_email_groups(self, email_groups: dict[str, str]) -> bool:
        """Update email distribution groups in settings.json and 2-way write-back to Excel."""
        if not email_groups:
            return False

        # 1. Update in-memory
        new_groups: dict[str, EmailGroupInfo] = {}
        for label, raw_email in email_groups.items():
            clean_label = str(label).strip()
            clean_raw = str(raw_email).strip()
            if not clean_label or not clean_raw:
                continue
            match = re.search(r"<([^>]+)>", clean_raw)
            clean_email = match.group(1).strip() if match else clean_raw
            new_groups[clean_label] = EmailGroupInfo(
                group_label=clean_label,
                email_string=clean_raw,
                clean_email=clean_email,
            )
        if not new_groups:
            return False

        self._email_groups = new_groups

        # 2. Persist to settings.json
        cfg_path = self._get_local_settings_path()
        try:
            cfg: dict[str, Any] = {}
            if cfg_path.exists():
                with open(cfg_path, "r", encoding="utf-8") as f:
                    cfg = json.load(f)
            cfg["email_groups"] = {lbl: info.email_string for lbl, info in new_groups.items()}
            cfg_path.parent.mkdir(parents=True, exist_ok=True)
            tmp = cfg_path.with_suffix(".tmp")
            with open(tmp, "w", encoding="utf-8") as f:
                json.dump(cfg, f, indent=2, ensure_ascii=False)
            tmp.replace(cfg_path)
            logger.info("Saved email groups to %s", cfg_path)
        except Exception as e:
            logger.warning("Could not persist email groups to %s: %s", cfg_path, e)

        # 3. Write-back to file_loaimay_nhommail.xlsx if exists
        target_path: Optional[Path] = None
        if is_unc_path(self.excel_path):
            resolved_wb = resolve_accessible_unc_path(self.excel_path, timeout=0.3)
            if resolved_wb and safe_exists(resolved_wb):
                target_path = Path(resolved_wb)
        elif safe_exists(self.excel_path):
            target_path = self.excel_path
        else:
            app_dir = get_app_base_dir()
            candidates = [
                app_dir / "file_loaimay_nhommail.xlsx",
                app_dir / "data" / "file_loaimay_nhommail.xlsx",
                app_dir / "config" / "file_loaimay_nhommail.xlsx",
                app_dir.parent / "config" / "file_loaimay_nhommail.xlsx",
            ]
            for c in candidates:
                if safe_exists(c):
                    target_path = c
                    break

        if target_path and target_path.exists():
            wb = None
            try:
                backup_path = target_path.with_suffix(f"{target_path.suffix}.bak")
                try:
                    shutil.copy2(str(target_path), str(backup_path))
                except Exception:
                    pass

                is_vba = target_path.suffix.lower() in (".xlsm", ".xltm")
                wb = openpyxl.load_workbook(str(target_path), keep_vba=is_vba)
                sheet_name = "Master" if "Master" in wb.sheetnames else wb.sheetnames[0]
                ws = wb[sheet_name]

                # Clear previous email columns F and G from row 2 onwards
                for r in range(2, max(ws.max_row + 1, len(new_groups) + 2)):
                    ws.cell(row=r, column=6).value = None
                    ws.cell(row=r, column=7).value = None

                # Write new email groups
                for r_idx, (lbl, info) in enumerate(new_groups.items(), start=2):
                    ws.cell(row=r_idx, column=6).value = lbl
                    ws.cell(row=r_idx, column=7).value = info.email_string

                wb.save(str(target_path))
                logger.info("Wrote %d email groups to %s", len(new_groups), target_path)
            except Exception as e:
                logger.error("Failed writing email groups to %s: %s", target_path, e)
            finally:
                if wb is not None:
                    try:
                        wb.close()
                    except Exception:
                        pass

        # 4. Also update loaimay_cache.json if present
        cache_paths = [Path("config/loaimay_cache.json"), Path("../config/loaimay_cache.json")]
        for cp in cache_paths:
            if cp.exists():
                try:
                    with open(cp, "r", encoding="utf-8") as f:
                        cdata = json.load(f)
                    master = cdata.get("Master", [])
                    email_list = list(new_groups.items())
                    for idx, row in enumerate(master[1:], start=0):
                        while len(row) < 7:
                            row.append(None)
                        if idx < len(email_list):
                            lbl, info = email_list[idx]
                            row[5] = lbl
                            row[6] = info.email_string
                        else:
                            row[5] = None
                            row[6] = None
                    if len(email_list) > len(master) - 1:
                        for idx in range(len(master) - 1, len(email_list)):
                            lbl, info = email_list[idx]
                            new_row = [None, None, None, None, None, lbl, info.email_string]
                            master.append(new_row)
                    cdata["Master"] = master
                    with open(cp, "w", encoding="utf-8") as f:
                        json.dump(cdata, f, indent=2, ensure_ascii=False)
                    logger.info("Updated cache %s with new email groups", cp)
                except Exception as e:
                    logger.debug("Could not update cache %s: %s", cp, e)

        return True

    def _get_local_settings_path(self) -> Path:
        if "PYTEST_CURRENT_TEST" in os.environ:
            import tempfile

            return Path(tempfile.gettempdir()) / "ssbom_pytest_isolated" / "settings.json"
        cand = Path("config/settings.json")
        if cand.exists():
            return cand
        cand_up = Path("../config/settings.json")
        if cand_up.exists():
            return cand_up
        return Path("config/settings.json")

    def get_model_names(self) -> list[str]:
        """Return sorted list of all unique machine/model names from Excel dictionary and local config.

        Includes all machine models from Column A in file_loaimay_nhommail.xlsx with all
        whitespace removed (e.g. 'Iris 2024' -> 'Iris2024', 'Polaris Next' -> 'PolarisNext'),
        plus baseline models and any user-configured custom models from settings.json.
        """
        if not self._is_loaded:
            self.load()
        names: set[str] = set()
        for m in self._machines:
            if m.machine_name:
                cleaned = re.sub(r"\s+", "", m.machine_name.strip())
                if cleaned:
                    names.add(cleaned)
        legacy_defaults = ["Virgo", "Libra2", "Iris2024", "Sirius2", "Mebius", "Polaris", "Leo"]
        for leg in legacy_defaults:
            names.add(re.sub(r"\s+", "", leg))

        # Include custom models and project configs from settings.json
        cfg_path = self._get_local_settings_path()
        if cfg_path.exists():
            try:
                with open(cfg_path, "r", encoding="utf-8") as f:
                    cfg = json.load(f)
                for c in cfg.get("custom_models", []):
                    cleaned = re.sub(r"\s+", "", str(c).strip())
                    if cleaned and "file://" not in cleaned.lower():
                        names.add(cleaned)

                proj_cfgs = cfg.get("project_configs", {})
                if isinstance(proj_cfgs, dict):
                    try:
                        from src.core.model_pruner import DEFAULT_MODEL_RULES

                        pruner_defaults = {re.sub(r"\s+", "", k).lower() for k in DEFAULT_MODEL_RULES.keys()}
                    except Exception:
                        pruner_defaults = set()

                    known_low = {n.lower() for n in names} | pruner_defaults
                    raw_proj_keys = [
                        re.sub(r"\s+", "", str(p).strip())
                        for p in proj_cfgs.keys()
                        if str(p).strip()
                    ]
                    all_low = known_low | {pk.lower() for pk in raw_proj_keys if pk}
                    for cleaned in raw_proj_keys:
                        cl_low = cleaned.lower()
                        if not cleaned or "file://" in cl_low:
                            continue
                        if cl_low in known_low:
                            names.add(cleaned)
                            continue
                        if len(cleaned) <= 2 or cleaned.endswith("_"):
                            continue
                        # Skip keystroke-by-keystroke typing/backspace intermediates (e.g. 'Vir' -> 'Virgo', 'Libra235pp' -> 'Libra235ppm')
                        is_staircase_prefix = any(
                            other != cl_low and other.startswith(cl_low)
                            for other in all_low
                        )
                        if not is_staircase_prefix:
                            names.add(cleaned)

                for d in cfg.get("deleted_models", []):
                    cleaned_d = re.sub(r"\s+", "", str(d).strip()).lower()
                    if cleaned_d:
                        names = {n for n in names if n.lower() != cleaned_d}
            except Exception as e:
                logger.debug("Could not read custom models from %s: %s", cfg_path, e)

        return sorted(names, key=lambda s: s.lower())

    def add_model_name(self, model_name: str) -> bool:
        """Register a new machine model both locally in settings.json and in master Excel if accessible."""
        cleaned = re.sub(r"\s+", "", model_name.strip())
        if not cleaned:
            return False

        # 1. Save to settings.json
        cfg_path = self._get_local_settings_path()
        try:
            cfg: dict[str, Any] = {}
            if cfg_path.exists():
                with open(cfg_path, "r", encoding="utf-8") as f:
                    cfg = json.load(f)
            custom_models = cfg.get("custom_models", [])
            deleted_models = cfg.get("deleted_models", [])
            if not isinstance(custom_models, list):
                custom_models = []
            if isinstance(deleted_models, list):
                deleted_models = [d for d in deleted_models if str(d).strip().lower() != cleaned.lower()]
                cfg["deleted_models"] = deleted_models
            if cleaned not in custom_models:
                custom_models.append(cleaned)
                cfg["custom_models"] = custom_models

                cfg_path.parent.mkdir(parents=True, exist_ok=True)
                tmp_path = cfg_path.with_suffix(".tmp")
                with open(tmp_path, "w", encoding="utf-8") as f:
                    json.dump(cfg, f, indent=2, ensure_ascii=False)
                tmp_path.replace(cfg_path)
                logger.info("Saved custom model '%s' to %s", cleaned, cfg_path)
        except Exception as exc:
            logger.warning("Could not persist custom model to %s: %s", cfg_path, exc)

        # 2. Try to sync to Master Excel if accessible
        if self.excel_path.exists():
            wb = None
            synced = False
            try:
                if not self._is_loaded:
                    self.load()
                exists_in_excel = any(m.machine_name.lower() == cleaned.lower() for m in self._machines)
                if not exists_in_excel:
                    is_vba = self.excel_path.suffix.lower() in (".xlsm", ".xltm")
                    wb = openpyxl.load_workbook(str(self.excel_path), keep_vba=is_vba)
                    sheet_name = "Master" if "Master" in wb.sheetnames else wb.sheetnames[0]
                    ws = wb[sheet_name]
                    target_row = ws.max_row + 1
                    ws.cell(row=target_row, column=1, value=cleaned)
                    wb.save(str(self.excel_path))
                    synced = True
                    logger.info("Synced new model '%s' to master Excel %s", cleaned, self.excel_path)
            except Exception as e:
                logger.warning("Could not sync model to master Excel %s: %s", self.excel_path, e)
            finally:
                if wb is not None:
                    try:
                        wb.close()
                    except Exception:
                        pass
            if synced:
                self.load(force_reload=True)

        return True

    def delete_model_name(self, model_name: str) -> bool:
        """Delete a machine model both locally in settings.json and in-memory."""
        cleaned = re.sub(r"\s+", "", model_name.strip())
        if not cleaned:
            return False

        cfg_path = self._get_local_settings_path()
        try:
            cfg: dict[str, Any] = {}
            if cfg_path.exists():
                with open(cfg_path, "r", encoding="utf-8") as f:
                    cfg = json.load(f)
            custom_models = cfg.get("custom_models", [])
            deleted_models = cfg.get("deleted_models", [])
            if not isinstance(custom_models, list):
                custom_models = []
            if isinstance(custom_models, list):
                custom_models = [c for c in custom_models if str(c).strip().lower() != cleaned.lower()]
                cfg["custom_models"] = custom_models
            if cleaned not in deleted_models:
                deleted_models.append(cleaned)
            cfg["deleted_models"] = deleted_models

            # Also remove from project_configs if present
            project_configs = cfg.get("project_configs", {})
            if isinstance(project_configs, dict) and cleaned in project_configs:
                project_configs.pop(cleaned, None)
                cfg["project_configs"] = project_configs

            cfg_path.parent.mkdir(parents=True, exist_ok=True)
            tmp_path = cfg_path.with_suffix(".tmp")
            with open(tmp_path, "w", encoding="utf-8") as f:
                json.dump(cfg, f, indent=2, ensure_ascii=False)
            tmp_path.replace(cfg_path)
            logger.info("Deleted model '%s' from %s", cleaned, cfg_path)
        except Exception as exc:
            logger.warning("Could not delete model from %s: %s", cfg_path, exc)

        # Invalidate in-memory structures
        if self._is_loaded:
            remaining = [
                m for m in self._machines
                if re.sub(r"\s+", "", m.machine_name.strip()).lower() != cleaned.lower()
            ]
            self._rebuild_indices(remaining)

        return True

    def add_or_update_machine_code(
        self,
        machine_name: str,
        new_code: str,
        variant: str = "",
        brand_segment: str = "",
        specs: str = "",
    ) -> bool:
        """Add or update a machine code in local configuration and sync to file_loaimay_nhommail.xlsx if accessible."""
        cleaned_code = new_code.strip().upper()
        if not cleaned_code:
            return False

        clean_m = re.sub(r"\s+", "", machine_name.strip())
        if not clean_m:
            return False

        # 1. Persist to local settings.json custom_model_codes (works offline, in tests, or read-only LAN)
        cfg_path = self._get_local_settings_path()
        try:
            cfg: dict[str, Any] = {}
            if cfg_path.exists():
                with open(cfg_path, "r", encoding="utf-8") as f:
                    cfg = json.load(f)
            custom_model_codes = cfg.get("custom_model_codes", {})
            if not isinstance(custom_model_codes, dict):
                custom_model_codes = {}
            curr_list = custom_model_codes.get(clean_m, [])
            if not isinstance(curr_list, list):
                curr_list = []
            if cleaned_code not in curr_list:
                curr_list.append(cleaned_code)
                custom_model_codes[clean_m] = curr_list
                cfg["custom_model_codes"] = custom_model_codes

                cfg_path.parent.mkdir(parents=True, exist_ok=True)
                tmp_path = cfg_path.with_suffix(".tmp")
                with open(tmp_path, "w", encoding="utf-8") as f:
                    json.dump(cfg, f, indent=2, ensure_ascii=False)
                tmp_path.replace(cfg_path)
                logger.info("Saved code '%s' for model '%s' to %s", cleaned_code, clean_m, cfg_path)
        except Exception as exc:
            logger.warning("Could not persist code to %s: %s", cfg_path, exc)

        # Immediately reflect the added code in in-memory indices so offline callers see it right away
        self._merge_custom_code_in_memory(clean_m, cleaned_code, variant=variant, brand_segment=brand_segment, specs=specs)

        # 2. Try 2-way write-back to file_loaimay_nhommail.xlsx if accessible
        if self.excel_path.exists():
            wb = None
            synced = False
            try:
                # Backup before writing
                backup_path = self.excel_path.with_suffix(f"{self.excel_path.suffix}.bak")
                try:
                    shutil.copy2(str(self.excel_path), str(backup_path))
                except Exception as e:
                    logger.warning("Could not create backup of dictionary: %s", e)

                is_vba = self.excel_path.suffix.lower() in (".xlsm", ".xltm")
                wb = openpyxl.load_workbook(str(self.excel_path), keep_vba=is_vba)
                sheet_name = "Master" if "Master" in wb.sheetnames else wb.sheetnames[0]
                ws = wb[sheet_name]

                target_row = -1
                found_existing = False

                # Search if machine_name already exists in Column A
                clean_search_name = clean_m.lower()
                for r_idx in range(2, ws.max_row + 1):
                    val_a = ws.cell(row=r_idx, column=1).value
                    val_b = ws.cell(row=r_idx, column=2).value

                    if val_a and re.sub(r"\s+", "", str(val_a)).lower() == clean_search_name:
                        # If variant is specified, try to match variant as well
                        if variant and val_b and str(val_b).strip().lower() != variant.strip().lower():
                            continue

                        target_row = r_idx
                        found_existing = True
                        break

                if found_existing:
                    # Append to existing row Column D
                    current_codes_val = ws.cell(row=target_row, column=4).value or ""
                    current_codes = [c.strip().upper() for c in str(current_codes_val).split(";") if c.strip()]
                    if cleaned_code not in current_codes:
                        current_codes.append(cleaned_code)
                        ws.cell(row=target_row, column=4, value="; ".join(current_codes))
                else:
                    # Append a new row at the end with whitespace-free machine name
                    target_row = ws.max_row + 1
                    ws.cell(row=target_row, column=1, value=clean_m)
                    ws.cell(row=target_row, column=2, value=variant.strip())
                    ws.cell(row=target_row, column=3, value=brand_segment.strip())
                    ws.cell(row=target_row, column=4, value=cleaned_code)
                    ws.cell(row=target_row, column=5, value=specs.strip())

                wb.save(str(self.excel_path))
                synced = True
                logger.info("Successfully updated machine code %s for machine %s in %s", cleaned_code, clean_m, self.excel_path)
            except Exception as exc:
                logger.error("Failed to write machine code to %s: %s", self.excel_path, exc)
            finally:
                if wb is not None:
                    try:
                        wb.close()
                    except Exception:
                        pass
            if synced:
                # Reload internal cache after closing handle
                self.load(force_reload=True)
        else:
            logger.debug("Dictionary file does not exist, skipping Excel sync: %s", self.excel_path)

        return True

    def get_machine_codes_for_model(self, model_name: str) -> list[str]:
        """Return all genuine 4-character machine codes associated with this model or model family."""
        if not self._is_loaded:
            self.load()
        cleaned_search = re.sub(r"\s+", "", model_name.strip()).lower()
        if not cleaned_search:
            return []

        codes: list[str] = []

        # 1. Exact match from loaded Excel dictionary
        for m in self._machines:
            if m.machine_name and re.sub(r"\s+", "", m.machine_name.strip()).lower() == cleaned_search:
                for c in m.machine_codes:
                    clean_c = c.strip().upper()
                    if clean_c and clean_c not in codes:
                        codes.append(clean_c)

        # 2. Exact match from settings.json custom_model_codes
        cfg_path = self._get_local_settings_path()
        if cfg_path.exists():
            try:
                with open(cfg_path, "r", encoding="utf-8") as f:
                    cfg = json.load(f)
                custom_codes_map = cfg.get("custom_model_codes", {})
                if isinstance(custom_codes_map, dict):
                    for k, v in custom_codes_map.items():
                        if re.sub(r"\s+", "", k.strip()).lower() == cleaned_search:
                            if isinstance(v, list):
                                for c in v:
                                    clean_c = str(c).strip().upper()
                                    if clean_c and clean_c not in codes:
                                        codes.append(clean_c)
            except Exception as e:
                logger.debug("Could not read custom_model_codes from %s: %s", cfg_path, e)

        # 3. If no exact match found, match by model family prefix / substring
        # (e.g. 'Sirius2' matches 'Sirius 2 (21ppm)', 'Sirius 2 (26ppm)';
        #       'Polaris' matches 'Polaris Next', 'Polaris E Model', 'Polaris E Plus';
        #       'Mebius' matches 'Mebius E', 'Mebius E Plus';
        #       '6thA4' matches '6th A4 Next', '6th A4 Plus', '6th A4 E')
        if not codes:
            for m in self._machines:
                m_clean = re.sub(r"\s+", "", m.machine_name.strip()).lower() if m.machine_name else ""
                if m_clean and (m_clean.startswith(cleaned_search) or cleaned_search.startswith(m_clean)):
                    for c in m.machine_codes:
                        clean_c = c.strip().upper()
                        if clean_c and clean_c not in codes:
                            codes.append(clean_c)

            if cfg_path.exists():
                try:
                    with open(cfg_path, "r", encoding="utf-8") as f:
                        cfg = json.load(f)
                    custom_codes_map = cfg.get("custom_model_codes", {})
                    if isinstance(custom_codes_map, dict):
                        for k, v in custom_codes_map.items():
                            k_clean = re.sub(r"\s+", "", k.strip()).lower()
                            if k_clean and (k_clean.startswith(cleaned_search) or cleaned_search.startswith(k_clean)):
                                if isinstance(v, list):
                                    for c in v:
                                        clean_c = str(c).strip().upper()
                                        if clean_c and clean_c not in codes:
                                            codes.append(clean_c)
                except Exception:
                    pass

        return codes

    def get_model_info_by_name(self, model_name: str) -> list[MachineInfo]:
        """Return all MachineInfo entries for this model."""
        if not self._is_loaded:
            self.load()
        cleaned = re.sub(r"\s+", "", model_name.strip()).lower()
        return [m for m in self._machines if re.sub(r"\s+", "", m.machine_name.strip()).lower() == cleaned]


_machine_dict_instances: dict[str, MachineDictService] = {}


def get_machine_dict_service(excel_path: str | Path | None = None) -> MachineDictService:
    """Return a cached singleton instance of MachineDictService."""
    key = str(excel_path or "default")
    if key not in _machine_dict_instances:
        svc = MachineDictService(excel_path)
        svc.load()
        _machine_dict_instances[key] = svc
    return _machine_dict_instances[key]

