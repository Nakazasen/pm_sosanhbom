"""Pure-Python service for discovering BOM machine folders and undoing archived source files.

Restores archived member CTTT workbooks (`phutrach/*.xls*`) and raw `PLM*` / `R3*` files
(`capnhat/` and `capnhat/old/`) back out to `<machine_dir>/`, optionally archiving active
`BOM_<MachineCode>.xlsm` into `capnhat/old/` so Step 4 Kanban reflects pending state.
"""

from __future__ import annotations

import datetime
import json
import logging
import re
import shutil
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

from src.services.bom_workspace_router import pick_latest_file

logger = logging.getLogger(__name__)

PROJECT_STATE_FILENAME = ".ssbom_project.json"
_EXCEL_SUFFIXES = (".xlsm", ".xlsx", ".xls")

_SKIP_DIR_NAMES = {
    "config",
    "logs",
    "backuptc14full",
    "phutrach",
    "capnhat",
    "old",
    "old_removed",
    "reports",
    "plm",
    "r3",
    "cttt",
    "__pycache__",
    ".git",
    "temp",
    "tmp",
    "sample_data",
    "scratch",
    "tests",
    "docs",
    "scripts",
    "src",
    "assets",
    "locales",
    "build",
    "dist",
    "apps",
    "installer",
    "release_artifacts",
    "release_update",
    "venv",
    ".venv",
    "packing",
    "data",
    "3 ký tự đầu",
}


def _is_member_excel(f_path: Path) -> bool:
    """Return True if f_path looks like a member CTTT Excel workbook (not BOM/PLM/R3/template)."""
    if not f_path.is_file():
        return False
    name = f_path.name
    if name.startswith("~$"):
        return False
    if f_path.suffix.lower() not in _EXCEL_SUFFIXES:
        return False
    upper = name.upper()
    if upper.startswith(("BOM_", "BOM ", "PLM", "R3", "TONGHOP")):
        return False
    if any(tok in upper for tok in ("TONGHOP", "FORM_SSBOM")):
        return False
    return True


@dataclass
class MachineUndoPlan:
    """Pre-flight scan result for undoing archived source files of one BOM machine folder."""

    machine_code: str
    model_name: str
    machine_dir: Path
    member_files: list[Path] = field(default_factory=list)
    plm_files: list[Path] = field(default_factory=list)
    r3_files: list[Path] = field(default_factory=list)
    master_bom_files: list[Path] = field(default_factory=list)
    lock_files: list[str] = field(default_factory=list)
    collision_files: list[str] = field(default_factory=list)

    @property
    def restorable_count(self) -> int:
        return len(self.member_files) + len(self.plm_files) + len(self.r3_files)

    @property
    def has_master_bom(self) -> bool:
        return len(self.master_bom_files) > 0

    @property
    def has_conflict(self) -> bool:
        return bool(self.lock_files or self.collision_files)

    def is_actionable(self, archive_master_bom: bool) -> bool:
        return self.restorable_count > 0 or (archive_master_bom and self.has_master_bom)


@dataclass
class UndoBatchResult:
    """Aggregated outcome after executing Undo across one or more BOM folders."""

    ok_codes: list[str] = field(default_factory=list)
    skipped_codes: list[str] = field(default_factory=list)
    errors: list[tuple[str, str]] = field(default_factory=list)
    moved_member_count: int = 0
    moved_plm_r3_count: int = 0
    archived_bom_count: int = 0
    restored_by_code: dict[str, dict[str, Any]] = field(default_factory=dict)


def _read_project_meta(machine_dir: Path) -> dict[str, Any]:
    state_file = machine_dir / PROJECT_STATE_FILENAME
    try:
        if state_file.is_file():
            loaded = json.loads(state_file.read_text(encoding="utf-8"))
            if isinstance(loaded, dict):
                return loaded
    except Exception as exc:
        logger.debug("Could not read %s: %s", state_file, exc)
    return {}


def _write_project_meta_atomic(machine_dir: Path, data: dict[str, Any]) -> None:
    if not machine_dir.is_dir():
        return
    state_file = machine_dir / PROJECT_STATE_FILENAME
    tmp_file = machine_dir / f"{PROJECT_STATE_FILENAME}.tmp"
    data["updated_at"] = datetime.datetime.now().isoformat(timespec="seconds")
    tmp_file.write_text(json.dumps(data, indent=2, ensure_ascii=False), encoding="utf-8")
    tmp_file.replace(state_file)


def record_archived_inputs_manifest(
    machine_dir: Path,
    plm_names: list[str],
    r3_names: list[str],
    member_names: list[str],
) -> None:
    """Persist exact filenames moved to phutrach/ and capnhat/old/ into .ssbom_project.json."""
    try:
        if not machine_dir.is_dir():
            return
        data = _read_project_meta(machine_dir)
        prev = data.get("last_archived_files")
        if not isinstance(prev, dict):
            prev = {}
        data["last_archived_files"] = {
            "plm_files": list(plm_names) if plm_names else list(prev.get("plm_files", [])),
            "r3_files": list(r3_names) if r3_names else list(prev.get("r3_files", [])),
            "member_files": list(member_names) if member_names else list(prev.get("member_files", [])),
            "archived_at": datetime.datetime.now().isoformat(timespec="seconds"),
        }
        _write_project_meta_atomic(machine_dir, data)
    except Exception as exc:
        logger.debug("Could not record archived inputs manifest in %s: %s", machine_dir, exc)


def _is_skipped_dir_name(name: str) -> bool:
    low = name.strip().lower()
    if not low or low.startswith("."):
        return True
    if low in _SKIP_DIR_NAMES:
        return True
    if any(tok in low for tok in ("backup", "archive", "_old")) or low.startswith("old_"):
        return True
    return False


def _is_bom_machine_dir(p: Path) -> bool:
    if not p.is_dir() or _is_skipped_dir_name(p.name):
        return False
    low = p.name.lower()
    if low.endswith("_bom"):
        return False
    if re.match(r"^(110|120|T10|T20|3V|TV)[A-Z0-9]{4,}", p.name.upper()):
        return True
    if (p / PROJECT_STATE_FILENAME).is_file():
        return True
    phutrach = p / "phutrach"
    if phutrach.is_dir():
        try:
            if any(f.is_file() and f.suffix.lower() in _EXCEL_SUFFIXES for f in phutrach.iterdir()):
                return True
        except OSError:
            pass
    cap_old = p / "capnhat" / "old"
    if cap_old.is_dir():
        try:
            if any(
                f.is_file() and f.name.upper().startswith(("PLM", "R3")) and f.suffix.lower() in _EXCEL_SUFFIXES
                for f in cap_old.iterdir()
            ):
                return True
        except OSError:
            pass
    return False


def discover_undo_machine_dirs(target_path: Path, max_depth: int = 6) -> list[Path]:
    """Recursively locate valid BOM machine folders inside target_path (or return [target_path])."""
    if not target_path or not target_path.is_dir():
        return []

    found: list[Path] = []
    seen: set[Path] = set()

    def _scan(current: Path, depth: int) -> None:
        try:
            items = list(current.iterdir())
        except OSError:
            return
        for item in items:
            if not item.is_dir() or _is_skipped_dir_name(item.name):
                continue
            if _is_bom_machine_dir(item):
                resolved = item.resolve()
                if resolved not in seen:
                    seen.add(resolved)
                    found.append(item)
            elif depth < max_depth:
                _scan(item, depth + 1)

    _scan(target_path, depth=1)
    if found:
        found.sort(key=lambda d: (d.parent.as_posix().lower(), d.name.upper()))
        return found

    if _is_bom_machine_dir(target_path):
        return [target_path]
    return []


def _infer_model_name(machine_dir: Path, meta: dict[str, Any], explicit_model: str = "") -> str:
    if explicit_model.strip():
        return explicit_model.strip()
    meta_model = str(meta.get("model_name") or "").strip()
    if meta_model:
        return meta_model
    parts = machine_dir.parts
    if len(parts) >= 4 and re.match(r"^\d{4}\.\d{2}$", machine_dir.parent.name):
        if machine_dir.parent.parent.name.upper() in ("MP", "PP", "DMT", "PMT"):
            return machine_dir.parent.parent.parent.name
    if len(parts) >= 3 and machine_dir.parent.name.upper() in ("MP", "PP", "DMT", "PMT"):
        return machine_dir.parent.parent.name
    return machine_dir.parent.name if machine_dir.parent else ""


def _select_archived_raw_files(
    candidates: list[Path],
    manifest_names: list[str] | None,
    capnhat_dir: Path,
) -> list[Path]:
    """Pick either exact manifest files or the single newest raw file from archived candidates."""
    if not candidates:
        return []
    if manifest_names:
        by_name: dict[str, Path] = {}
        wanted = set(manifest_names)
        # Prefer capnhat/ over capnhat/old/, then newest mtime
        def _rank(p: Path) -> tuple[int, int]:
            in_capnhat = 1 if p.parent == capnhat_dir else 0
            try:
                mtime_ns = p.stat().st_mtime_ns
            except OSError:
                mtime_ns = 0
            return (in_capnhat, mtime_ns)

        for cand in sorted(candidates, key=_rank, reverse=True):
            if cand.name in wanted and cand.name not in by_name:
                by_name[cand.name] = cand
        if by_name:
            return [by_name[name] for name in manifest_names if name in by_name]

    latest = pick_latest_file(candidates)
    return [latest] if latest is not None else []


def inspect_machine_undo_plan(
    machine_dir: Path,
    machine_code: str = "",
    model_name: str = "",
) -> MachineUndoPlan:
    """Scan a single BOM machine folder to build an Undo plan + lock/collision report."""
    meta = _read_project_meta(machine_dir)
    code = (machine_code or str(meta.get("machine_code") or "") or machine_dir.name).strip().upper()
    model = _infer_model_name(machine_dir, meta, explicit_model=model_name)

    if not machine_dir.is_dir():
        return MachineUndoPlan(machine_code=code, model_name=model, machine_dir=machine_dir)

    phutrach_dir = machine_dir / "phutrach"
    capnhat_dir = machine_dir / "capnhat"
    capnhat_old_dir = capnhat_dir / "old"

    lock_files: list[str] = []
    seen_locks: set[str] = set()
    for scan_dir in (machine_dir, phutrach_dir, capnhat_dir, capnhat_old_dir):
        if not scan_dir.is_dir():
            continue
        try:
            for item in sorted(scan_dir.iterdir(), key=lambda p: p.name.lower()):
                if item.is_file() and item.name.startswith("~$") and item.name not in seen_locks:
                    seen_locks.add(item.name)
                    lock_files.append(item.name)
        except OSError:
            pass

    root_excels: list[Path] = []
    master_bom_files: list[Path] = []
    try:
        for item in sorted(machine_dir.iterdir(), key=lambda p: p.name.lower()):
            if not item.is_file() or item.name.startswith("~$"):
                continue
            if item.suffix.lower() not in _EXCEL_SUFFIXES:
                continue
            root_excels.append(item)
            if item.name.upper().startswith("BOM_"):
                master_bom_files.append(item)
    except OSError:
        pass

    member_files: list[Path] = []
    if phutrach_dir.is_dir():
        try:
            member_files = sorted(
                (f for f in phutrach_dir.iterdir() if _is_member_excel(f)),
                key=lambda p: p.name.lower(),
            )
        except OSError:
            member_files = []

    all_plm_arch: list[Path] = []
    all_r3_arch: list[Path] = []
    for sub in (capnhat_dir, capnhat_old_dir):
        if not sub.is_dir():
            continue
        try:
            for item in sub.iterdir():
                if not item.is_file() or item.name.startswith("~$"):
                    continue
                if item.suffix.lower() not in _EXCEL_SUFFIXES:
                    continue
                up = item.name.upper()
                if up.startswith("PLM"):
                    all_plm_arch.append(item)
                elif up.startswith("R3"):
                    all_r3_arch.append(item)
        except OSError:
            pass

    manifest = meta.get("last_archived_files")
    if not isinstance(manifest, dict):
        manifest = {}

    plm_files = _select_archived_raw_files(
        all_plm_arch,
        manifest.get("plm_files") if isinstance(manifest.get("plm_files"), list) else None,
        capnhat_dir,
    )
    r3_files = _select_archived_raw_files(
        all_r3_arch,
        manifest.get("r3_files") if isinstance(manifest.get("r3_files"), list) else None,
        capnhat_dir,
    )

    collision_files: list[str] = []
    seen_collisions: set[str] = set()

    def _add_collision(name: str) -> None:
        if name not in seen_collisions:
            seen_collisions.add(name)
            collision_files.append(name)

    for src in member_files + plm_files + r3_files:
        if (machine_dir / src.name).exists():
            _add_collision(src.name)

    if plm_files:
        for rf in root_excels:
            if rf.name.upper().startswith("PLM"):
                _add_collision(rf.name)

    if r3_files:
        for rf in root_excels:
            if rf.name.upper().startswith("R3"):
                _add_collision(rf.name)

    return MachineUndoPlan(
        machine_code=code,
        model_name=model,
        machine_dir=machine_dir,
        member_files=member_files,
        plm_files=plm_files,
        r3_files=r3_files,
        master_bom_files=master_bom_files,
        lock_files=lock_files,
        collision_files=collision_files,
    )


def _format_conflict_reason(plan: MachineUndoPlan) -> str:
    parts: list[str] = []
    if plan.lock_files:
        parts.append("LOCK: " + ", ".join(plan.lock_files))
    if plan.collision_files:
        parts.append("EXISTS: " + ", ".join(plan.collision_files))
    return "; ".join(parts) or "CONFLICT"


def _archive_master_bom_to_old(bom_file: Path, capnhat_old_dir: Path) -> Path:
    capnhat_old_dir.mkdir(parents=True, exist_ok=True)
    stamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
    dest = capnhat_old_dir / f"{bom_file.stem}_undo_{stamp}{bom_file.suffix}"
    counter = 1
    while dest.exists():
        dest = capnhat_old_dir / f"{bom_file.stem}_undo_{stamp}_{counter}{bom_file.suffix}"
        counter += 1
    shutil.move(str(bom_file), str(dest))
    return dest


def execute_undo_plans(
    plans: list[MachineUndoPlan],
    archive_master_bom: bool = True,
) -> UndoBatchResult:
    """Execute validated Undo plans cleanly; refuses any folder with locks or filename collisions."""
    result = UndoBatchResult()

    for plan in plans:
        fresh = inspect_machine_undo_plan(
            plan.machine_dir,
            machine_code=plan.machine_code,
            model_name=plan.model_name,
        )
        if fresh.has_conflict:
            result.errors.append((fresh.machine_code, _format_conflict_reason(fresh)))
            continue

        if not fresh.is_actionable(archive_master_bom):
            result.skipped_codes.append(fresh.machine_code)
            continue

        m_dir = fresh.machine_dir
        capnhat_old_dir = m_dir / "capnhat" / "old"
        restored_plm: Path | None = None
        restored_r3: Path | None = None
        restored_members: list[Path] = []
        archived_boms: list[Path] = []
        move_journal: list[tuple[Path, Path]] = []

        # Pre-flight write-lock probe on all files to be moved (catches locks without ~$ sentinel)
        probe_targets: list[Path] = []
        if archive_master_bom:
            probe_targets.extend(fresh.master_bom_files)
        probe_targets.extend(fresh.member_files)
        probe_targets.extend(fresh.plm_files)
        probe_targets.extend(fresh.r3_files)
        locked_probe = None
        for tf in probe_targets:
            if tf.is_file():
                try:
                    with open(tf, "r+b"):
                        pass
                except OSError as lock_exc:
                    locked_probe = (tf.name, str(lock_exc))
                    break
        if locked_probe is not None:
            result.errors.append(
                (fresh.machine_code, f"File đang bị khóa / không thể di chuyển ({locked_probe[0]}): {locked_probe[1]}")
            )
            continue

        archived_cnt_this = 0
        moved_member_this = 0
        moved_plm_r3_this = 0

        try:
            if archive_master_bom and fresh.master_bom_files:
                for bom_f in fresh.master_bom_files:
                    dest_bom = _archive_master_bom_to_old(bom_f, capnhat_old_dir)
                    move_journal.append((bom_f, dest_bom))
                    archived_boms.append(dest_bom)
                    archived_cnt_this += 1

            for mf in fresh.member_files:
                dest_mf = m_dir / mf.name
                shutil.move(str(mf), str(dest_mf))
                move_journal.append((mf, dest_mf))
                restored_members.append(dest_mf)
                moved_member_this += 1

            for pf in fresh.plm_files:
                dest_pf = m_dir / pf.name
                shutil.move(str(pf), str(dest_pf))
                move_journal.append((pf, dest_pf))
                restored_plm = dest_pf
                moved_plm_r3_this += 1

            for rf in fresh.r3_files:
                dest_rf = m_dir / rf.name
                shutil.move(str(rf), str(dest_rf))
                move_journal.append((rf, dest_rf))
                restored_r3 = dest_rf
                moved_plm_r3_this += 1

            state_file = m_dir / PROJECT_STATE_FILENAME
            if state_file.is_file():
                meta = _read_project_meta(m_dir)
                meta.pop("last_archived_files", None)
                meta["last_undo_at"] = datetime.datetime.now().isoformat(timespec="seconds")
                if archive_master_bom and archived_boms:
                    meta["step4_completed"] = False
                    meta["bom_output_file"] = ""
                _write_project_meta_atomic(m_dir, meta)

            result.archived_bom_count += archived_cnt_this
            result.moved_member_count += moved_member_this
            result.moved_plm_r3_count += moved_plm_r3_this
            result.restored_by_code[fresh.machine_code] = {
                "machine_dir": m_dir,
                "plm_file": restored_plm,
                "r3_file": restored_r3,
                "member_files": restored_members,
                "bom_archived": bool(archived_boms),
                "archived_bom_paths": archived_boms,
            }
            result.ok_codes.append(fresh.machine_code)
        except Exception as exc:
            logger.error("Undo failed for %s (%s): %s — rolling back %d moves", fresh.machine_code, m_dir, exc, len(move_journal))
            for orig_src, moved_dst in reversed(move_journal):
                try:
                    if moved_dst.exists() and not orig_src.exists():
                        orig_src.parent.mkdir(parents=True, exist_ok=True)
                        shutil.move(str(moved_dst), str(orig_src))
                except Exception as rb_exc:
                    logger.error("Rollback failed (%s -> %s): %s", moved_dst, orig_src, rb_exc)
            result.errors.append((fresh.machine_code, str(exc)))

    return result
