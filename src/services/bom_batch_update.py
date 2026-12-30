"""Find machine folders with new PLM/R3 files and update their BOM workbooks one after another."""

from __future__ import annotations

from dataclasses import dataclass, field
import logging
import os
from pathlib import Path
from typing import Any, Callable, Iterable, Optional

from src.core.inheritance_engine import InheritanceEngine
from src.services.bom_workspace_router import extract_part_code_from_text, pick_latest_file

logger = logging.getLogger(__name__)

_SKIP_DIRS = frozenset(
    {
        "capnhat", "old", "old_removed", "plm", "r3", "cttt", "reports", "phutrach", "secondsource",
        "second_source", "data", ".git", ".bak", "venv", "backuptc14full",
    }
)
_BOM_EXT = (".xlsx", ".xlsm")
_SOURCE_EXT = (".xlsx", ".xlsm", ".xls")


@dataclass
class BOMUpdateJob:
    """One BOM workbook together with the PLM/R3 files waiting in its folder."""

    machine_dir: Path
    bom_file: Path
    plm_file: Optional[Path] = None
    r3_file: Optional[Path] = None
    plm_is_new: bool = False
    r3_is_new: bool = False

    @property
    def machine_code(self) -> str:
        return extract_part_code_from_text(self.bom_file.stem) or self.machine_dir.name

    @property
    def has_new_source(self) -> bool:
        return self.plm_is_new or self.r3_is_new


@dataclass
class BOMUpdateOutcome:
    """Result of one job; a source listed in ``updated`` was written into the workbook."""

    job: BOMUpdateJob
    updated: list[str] = field(default_factory=list)
    errors: list[str] = field(default_factory=list)

    @property
    def ok(self) -> bool:
        return bool(self.updated) and not self.errors


def _mtime(path: Optional[Path]) -> float:
    try:
        return path.stat().st_mtime if path is not None else 0.0
    except OSError:
        return 0.0


def inspect_machine_folder(folder: Path) -> tuple[Optional[BOMUpdateJob], list[Path]]:
    """Return the update job of ``folder`` (None when there is nothing to update) and its sub-folders."""
    boms: list[Path] = []
    plms: list[Path] = []
    r3s: list[Path] = []
    subdirs: list[Path] = []
    try:
        with os.scandir(folder) as it:
            for entry in it:
                name = entry.name
                try:
                    if entry.is_dir(follow_symlinks=False):
                        low = name.lower()
                        if low not in _SKIP_DIRS and not low.startswith("backup_before_"):
                            subdirs.append(Path(entry.path))
                        continue
                except OSError:
                    continue
                if name.startswith(("~$", ".~")):
                    continue
                up, ext = name.upper(), Path(name).suffix.lower()
                if up.startswith("BOM") and ext in _BOM_EXT:
                    boms.append(Path(entry.path))
                elif up.startswith("PLM") and ext in _SOURCE_EXT:
                    plms.append(Path(entry.path))
                elif up.startswith("R3") and ext in _SOURCE_EXT:
                    r3s.append(Path(entry.path))
    except OSError as exc:
        logger.warning("Cannot read folder %s: %s", folder, exc)
        return None, []

    bom = pick_latest_file(boms)
    plm, r3 = pick_latest_file(plms), pick_latest_file(r3s)
    if bom is None or (plm is None and r3 is None):
        # A folder that already holds a BOM is a machine folder: nothing deeper to look for.
        return None, [] if bom is not None else subdirs
    bom_time = _mtime(bom)
    return (
        BOMUpdateJob(
            machine_dir=folder,
            bom_file=bom,
            plm_file=plm,
            r3_file=r3,
            plm_is_new=plm is not None and _mtime(plm) > bom_time,
            r3_is_new=r3 is not None and _mtime(r3) > bom_time,
        ),
        [],
    )


def discover_update_jobs(
    folders: Iterable[Path],
    *,
    max_depth: int = 5,
    is_cancelled: Callable[[], bool] = lambda: False,
) -> list[BOMUpdateJob]:
    """Walk ``folders`` (read-only) and list every BOM that has a PLM/R3 file next to it."""
    jobs: list[BOMUpdateJob] = []
    seen: set[str] = set()
    queue = [(Path(f), 0) for f in folders]
    while queue and not is_cancelled():
        folder, depth = queue.pop()
        key = str(folder).rstrip("\\/").lower()
        if key in seen:
            continue
        seen.add(key)
        job, subdirs = inspect_machine_folder(folder)
        if job is not None:
            jobs.append(job)
        elif depth < max_depth:
            queue.extend((d, depth + 1) for d in subdirs)
    jobs.sort(key=lambda j: (not j.has_new_source, str(j.machine_dir).lower()))
    return jobs


def run_update_job(
    job: BOMUpdateJob,
    *,
    do_plm: bool,
    do_r3: bool,
    archive_raw_files: bool = True,
    engine: Any = None,
) -> BOMUpdateOutcome:
    """Update one workbook. A PLM failure never hides the R3 result, and the reverse."""
    engine = engine or InheritanceEngine()
    outcome = BOMUpdateOutcome(job)
    archive_dir = job.bom_file.parent / "capnhat" / "old" if archive_raw_files else None
    steps = (
        ("PLM", do_plm, job.plm_file, engine.update_workbook_with_inheritance, "new_plm_data"),
        ("R3", do_r3, job.r3_file, engine.update_r3_in_workbook, "new_r3_data"),
    )
    for label, wanted, source, update, data_arg in steps:
        if not wanted or source is None:
            continue
        try:
            summary = update(
                workbook_path=job.bom_file,
                archive_dir=archive_dir,
                source_raw_file=source if archive_raw_files else None,
                **{data_arg: source},
            )
            if summary.success:
                outcome.updated.append(label)
            else:
                outcome.errors.append(f"{label}: {summary.message}")
        except Exception as exc:
            logger.error("Batch %s update failed for %s: %s", label, job.bom_file, exc, exc_info=True)
            outcome.errors.append(f"{label}: {exc}")
    return outcome
