"""Production-grade Smart Router & Sync Engine for PLM and SAP R3 BOM files.

Automatically routes downloaded or loose PLM_<Part>.xlsx and R3_<Part>_<date>.xls files
into existing <PartCode> machine folders across flat or multi-level hierarchies
(<Root>/<Model>/<Stage>/<YYYY.MM>/<PartCode>/), while:
1. Cleaning up outer duplicate copies once safely placed inside <PartCode>/ (Rule A1).
2. Preserving files at the download root with clear reporting when <PartCode>/ has not
   been created yet, never auto-creating empty folders without engineer .xlsm files (Rule A2).
3. Archiving superseded PLM_*/R3_* files into <PartCode>/capnhat/old/ so each machine folder
   maintains a single active source of truth, and flagging folders that already contain a
   consolidated BOM_<Part>.xlsx for 1-click Inheritance Update (Rule A3).
"""

from __future__ import annotations

import datetime
import hashlib
import json
import logging
import os
import re
import shutil
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Tuple, Union

from src.core.path_utils import (
    is_incomplete_unc_path,
    is_unc_path,
    resolve_accessible_unc_path,
    safe_is_dir,
)

logger = logging.getLogger(__name__)


def _safe_existing_dir(path: Path | str | None, *, timeout: float = 0.35) -> Optional[Path]:
    """Return an existing directory Path, guarding incomplete/offline UNC hosts against SMB hangs."""
    if path is None:
        return None
    raw = str(path).strip().strip('"').strip("'")
    if not raw or is_incomplete_unc_path(raw):
        return None
    if is_unc_path(raw):
        resolved = resolve_accessible_unc_path(raw, timeout=timeout)
        if not resolved or not safe_is_dir(resolved):
            return None
        return Path(resolved)
    cand = Path(raw)
    return cand if safe_is_dir(cand) else None

PART_CODE_EXACT_RE = re.compile(r"^(?:[0-9]{3}|[A-Z][0-9]{2})[A-Z0-9]{6,10}$", re.IGNORECASE)
DATED_PART_CODE_PREFIX_RE = re.compile(
    r"^((?:[0-9]{3}|[A-Z][0-9]{2})[A-Z0-9]{7})"
    r"(?:\.(?:\s*\d{1,2}(?:\.\d{1,4}){0,2})?|\.\s*|\s+\d{1,2}\.\d{1,2}(?:\.\d{2,4})?)$",
    re.IGNORECASE,
)
PART_CODE_SEARCH_RE = re.compile(
    r"(?:^|[^A-Z0-9])(?:PLM[-_]|R3[-_])?((?:[0-9]{3}|[A-Z][0-9]{2})[A-Z0-9]{6,10})(?:[^A-Z0-9]|$)",
    re.IGNORECASE,
)
YEAR_MONTH_RE = re.compile(r"^20\d{2}\.(?:0[1-9]|1[0-2])$")

SKIP_TRAVERSAL_DIRS = frozenset({
    "config",
    "logs",
    "backuptc14full",
    "phutrach",
    "capnhat",
    "old",
    "reports",
    "plm",
    "r3",
    "cttt",
    "secondsource",
    "second_source",
    "__pycache__",
    ".git",
    ".pytest_cache",
    "temp",
    "scratch",
    ".staging",
    "apps",
})

EXCEL_SUFFIXES = (".xlsx", ".xlsm", ".xls")


def is_ignored_temp_file(name: str) -> bool:
    """Return True if filename is an Office lock file or temporary artifact."""
    low = name.lower()
    return (
        name.startswith("~$")
        or low.endswith(".tmp")
        or low.endswith(".crdownload")
        or low.endswith(".download")
        or low.endswith(".pure.xlsx")
    )


def pick_latest_file(candidates: Sequence[Path]) -> Optional[Path]:
    """Deterministically pick the most recently modified valid file from candidates."""
    valid: List[Tuple[int, str, Path]] = []
    for p in candidates:
        try:
            if not p.is_file() or is_ignored_temp_file(p.name):
                continue
            st = p.stat()
            valid.append((st.st_mtime_ns, p.name.upper(), p))
        except OSError:
            continue
    if not valid:
        return None
    valid.sort(key=lambda item: (item[0], item[1]), reverse=True)
    return valid[0][2]


def normalize_10char_part_code(text: str) -> str:
    """Strip operator-appended date notes (e.g. '. 13.11', '.9.11', ' 9.11') from 10-char codes."""
    if not text:
        return ""
    clean = str(text).strip()
    m_dated = DATED_PART_CODE_PREFIX_RE.match(clean)
    if m_dated:
        return m_dated.group(1).upper()
    return clean.upper()


def extract_part_code_from_text(text: str) -> Optional[str]:
    """Extract 10-character Kyocera machine/material part code from filename or folder name."""
    if not text:
        return None
    clean = text.strip()
    m_dated = DATED_PART_CODE_PREFIX_RE.match(clean)
    if m_dated:
        return m_dated.group(1).upper()
    if PART_CODE_EXACT_RE.match(clean):
        return clean.upper()
    m = PART_CODE_SEARCH_RE.search(clean)
    if m:
        return m.group(1).upper()
    return None


def classify_bom_source_file(
    file_path: Path,
    known_codes: Optional[Sequence[str]] = None,
) -> Tuple[Optional[str], Optional[str]]:
    """Return (part_code, kind) where kind is 'PLM' or 'R3', or (None, None) if not a raw BOM file."""
    name = file_path.name
    if is_ignored_temp_file(name):
        return None, None
    if file_path.suffix.lower() not in EXCEL_SUFFIXES:
        return None, None

    up = name.upper()
    if up.startswith("BOM_") or "TONGHOP" in up or up.startswith("FORMNGUOIDUNG"):
        return None, None

    kind: Optional[str] = None
    if up.startswith("PLM_") or up.startswith("PLM-") or "_PLM_" in up:
        kind = "PLM"
    elif up.startswith("R3_") or up.startswith("R3-") or "_R3_" in up:
        kind = "R3"
    else:
        return None, None

    stem_up = file_path.stem.upper()
    if known_codes:
        norm_known = [normalize_10char_part_code(str(c)) for c in known_codes if str(c).strip()]
        for kc in sorted({k for k in norm_known if k}, key=len, reverse=True):
            if kc in stem_up:
                return kc, kind

    part = extract_part_code_from_text(file_path.stem)
    if not part:
        return None, None
    return part, kind


def _sha256_file(path: Path) -> str:
    h = hashlib.sha256()
    with open(path, "rb") as fp:
        while chunk := fp.read(65536):
            h.update(chunk)
    return h.hexdigest()


def _is_protected_backup_path(path: Path) -> bool:
    for part in path.parts:
        low = part.lower()
        if low.startswith("backup_before_") or low in (
            "backuptc14full",
            "capnhat",
            "old",
            "secondsource",
            "second_source",
        ):
            return True
    return False


def _score_candidate_machine_dir(folder: Path) -> Tuple[int, str, int]:
    """Rank candidate <PartCode> folders when the same part code exists across multiple months/runs.

    Higher tuple wins:
    1. Active unconsolidated workspace (has member .xlsm or .ssbom_project.json not finished) -> +2,
       or has any files -> +1.
    2. Year.Month path segment (e.g. '2026.11' > '2026.09') if present.
    3. Directory mtime_ns.
    """
    active_score = 0
    ym_token = ""
    mtime_ns = 0

    for seg in folder.parts:
        if YEAR_MONTH_RE.match(seg):
            ym_token = max(ym_token, seg)

    try:
        mtime_ns = folder.stat().st_mtime_ns
        meta_file = folder / ".ssbom_project.json"
        if meta_file.is_file():
            try:
                meta = json.loads(meta_file.read_text(encoding="utf-8"))
                if not meta.get("step4_completed", False):
                    active_score = 2
                else:
                    active_score = 1
            except Exception:
                active_score = 1

        with os.scandir(folder) as it:
            for entry in it:
                if not entry.is_file() or is_ignored_temp_file(entry.name):
                    continue
                up = entry.name.upper()
                if entry.name.lower().endswith(EXCEL_SUFFIXES):
                    mtime_ns = max(mtime_ns, entry.stat().st_mtime_ns)
                    if not up.startswith(("PLM_", "R3_", "BOM_")) and "TONGHOP" not in up:
                        active_score = max(active_score, 2)
                    elif active_score == 0:
                        active_score = 1
    except OSError:
        pass

    return (active_score, ym_token, mtime_ns)


@dataclass
class BOMRouteAction:
    """Result of routing a single PLM or SAP R3 file."""

    part_code: str
    kind: str  # "PLM" | "R3"
    source_path: Path
    status: str  # "routed" | "updated" | "already_in_place" | "unmatched" | "error"
    target_dir: Optional[Path] = None
    dest_path: Optional[Path] = None
    archived_paths: List[Path] = field(default_factory=list)
    removed_outer_copy: bool = False
    has_existing_bom_output: bool = False
    existing_bom_file: Optional[Path] = None
    error: str = ""

    @property
    def is_routed(self) -> bool:
        return self.status in (
            "routed",
            "updated",
            "already_in_place",
            "routed_new",
            "routed_updated",
            "already_current",
        )

    @property
    def source_file(self) -> Path:
        return self.source_path

    @property
    def target_file(self) -> Optional[Path]:
        return self.dest_path

    @property
    def source_type(self) -> str:
        return self.kind

    @property
    def archived_files(self) -> List[Path]:
        return self.archived_paths

    @property
    def needs_bom_inheritance_update(self) -> bool:
        return self.status in ("routed", "updated", "routed_new", "routed_updated") and self.has_existing_bom_output

    @property
    def existing_bom_output(self) -> Optional[Path]:
        return self.existing_bom_file

    @property
    def message(self) -> str:
        return self.error


@dataclass
class BOMSyncSummary:
    """Aggregated outcome of a batch PLM/R3 routing or folder sync operation."""

    actions: List[BOMRouteAction] = field(default_factory=list)

    def record(self, action: Optional[BOMRouteAction]) -> None:
        """Append a routing action if present."""
        if action is not None:
            self.actions.append(action)

    @property
    def routed_new_count(self) -> int:
        return sum(1 for a in self.actions if a.status in ("routed", "routed_new"))

    @property
    def routed_updated_count(self) -> int:
        return sum(1 for a in self.actions if a.status in ("updated", "routed_updated"))

    @property
    def already_current_count(self) -> int:
        return sum(1 for a in self.actions if a.status in ("already_in_place", "already_current"))

    @property
    def total_routed_count(self) -> int:
        return sum(1 for a in self.actions if a.is_routed)

    @property
    def placed_count(self) -> int:
        return self.total_routed_count

    @property
    def unmatched_actions(self) -> List[BOMRouteAction]:
        return [a for a in self.actions if a.status in ("unmatched", "unmatched_keep_root")]

    @property
    def unmatched_count(self) -> int:
        return len(self.unmatched_actions)

    @property
    def unmatched_parts(self) -> List[str]:
        return sorted({a.part_code for a in self.unmatched_actions if a.part_code})

    @property
    def archived(self) -> List[Path]:
        return [p for a in self.actions for p in a.archived_paths]

    @property
    def error_actions(self) -> List[BOMRouteAction]:
        return [a for a in self.actions if a.status == "error"]

    @property
    def errors(self) -> List[BOMRouteAction]:
        return self.error_actions

    @property
    def inheritance_update_targets(self) -> List[BOMRouteAction]:
        """Unique BOMRouteAction entries (per machine folder) needing BOM Inheritance Update."""
        seen: set[Path] = set()
        targets: List[BOMRouteAction] = []
        for a in self.actions:
            if (
                a.needs_bom_inheritance_update
                and a.target_dir is not None
                and a.existing_bom_file is not None
            ):
                resolved = a.target_dir.resolve()
                if resolved not in seen:
                    seen.add(resolved)
                    targets.append(a)
        return targets


class BOMWorkspaceRouter:
    """Smart multi-level workspace discovery and safe PLM/R3 file distribution engine."""

    def __init__(self, max_depth: int = 4) -> None:
        self.max_depth = max_depth
        self._index_cache: Dict[Path, Dict[str, List[Path]]] = {}

    def clear_cache(self) -> None:
        """Clear cached folder discovery results."""
        self._index_cache.clear()

    def discover_machine_folders(
        self,
        roots: Sequence[Path],
        *,
        use_cache: bool = False,
    ) -> Dict[str, List[Path]]:
        """Discover existing <PartCode> machine folders up to max_depth under given roots."""
        merged: Dict[str, List[Path]] = {}
        seen_dirs: set[Path] = set()

        for raw_root in roots:
            if not raw_root:
                continue
            try:
                safe_root = _safe_existing_dir(raw_root)
                if safe_root is None:
                    continue
                root = safe_root.resolve()
            except OSError:
                continue

            if use_cache and root in self._index_cache:
                root_map = self._index_cache[root]
            else:
                root_map = self._scan_single_root(root, max_depth=self.max_depth)
                if use_cache:
                    self._index_cache[root] = root_map

            for code, paths in root_map.items():
                bucket = merged.setdefault(code, [])
                for p in paths:
                    if p not in seen_dirs:
                        seen_dirs.add(p)
                        bucket.append(p)

        for code, bucket in merged.items():
            if len(bucket) > 1:
                bucket.sort(key=_score_candidate_machine_dir, reverse=True)
        return merged

    def _scan_single_root(self, root: Path, max_depth: int) -> Dict[str, List[Path]]:
        found: Dict[str, List[Path]] = {}

        # Check if root itself is a <PartCode> machine folder (including dated suffix variants)
        root_code = extract_part_code_from_text(root.name)
        if root_code and root.name.strip().upper().startswith(root_code):
            found.setdefault(root_code, []).append(root)
            return found

        def _walk(curr: Path, depth: int) -> None:
            if depth > max_depth:
                return
            try:
                with os.scandir(curr) as it:
                    entries = list(it)
            except OSError:
                return

            for entry in entries:
                try:
                    if not entry.is_dir(follow_symlinks=False):
                        continue
                except OSError:
                    continue

                dname = entry.name
                dlow = dname.lower()
                if dlow in SKIP_TRAVERSAL_DIRS or dlow.startswith("backup_before_") or dname.startswith("."):
                    continue

                entry_path = Path(entry.path)
                code = extract_part_code_from_text(dname)
                if code and dname.strip().upper().startswith(code):
                    found.setdefault(code, []).append(entry_path)
                    # Do not recurse inside a <PartCode> leaf folder
                    continue

                if depth < max_depth:
                    _walk(entry_path, depth + 1)

        _walk(root, 1)
        return found

    def resolve_target_folder(
        self,
        part_code: str,
        dest_dir: Path,
        *,
        model_name: Optional[str] = None,
        known_machine_dirs: Optional[Dict[str, Path]] = None,
        extra_roots: Optional[Sequence[Path]] = None,
        use_cache: bool = False,
    ) -> Optional[Path]:
        """Resolve an EXISTING <PartCode> folder for routing, or None if not created yet (Rule A2)."""
        code_up = normalize_10char_part_code(part_code)
        if not code_up:
            return None

        # 1. Explicit active session machine folder (highest priority if folder already exists)
        if known_machine_dirs:
            norm_known: Dict[str, Path] = {}
            for k, v in known_machine_dirs.items():
                if k and v:
                    nk = normalize_10char_part_code(str(k))
                    if nk:
                        norm_known[nk] = Path(v)
            explicit = norm_known.get(code_up)
            if explicit is not None:
                safe_explicit = _safe_existing_dir(explicit)
                if safe_explicit is not None:
                    return safe_explicit

        # 2. Direct child fast-path (supports dated folders like 110C2G2US1. 13.11 and ranks duplicates)
        try:
            safe_dest = _safe_existing_dir(dest_dir)
            if safe_dest is not None:
                dest_dir = safe_dest
                dest_code = extract_part_code_from_text(dest_dir.name)
                if dest_code == code_up and dest_dir.name.strip().upper().startswith(code_up):
                    return dest_dir
                direct_candidates: List[Path] = []
                with os.scandir(dest_dir) as it:
                    for entry in it:
                        try:
                            if not entry.is_dir(follow_symlinks=False):
                                continue
                        except OSError:
                            continue
                        dlow = entry.name.lower()
                        if dlow in SKIP_TRAVERSAL_DIRS or dlow.startswith("backup_before_") or entry.name.startswith("."):
                            continue
                        d_code = extract_part_code_from_text(entry.name)
                        if d_code == code_up and entry.name.strip().upper().startswith(code_up):
                            direct_candidates.append(Path(entry.path))
                if direct_candidates:
                    return (
                        direct_candidates[0]
                        if len(direct_candidates) == 1
                        else max(direct_candidates, key=_score_candidate_machine_dir)
                    )
        except OSError:
            pass

        # 3. Multi-level hierarchy search across dest_dir, sibling model dir (for multi-model batches), and extra_roots
        search_roots: List[Path] = [dest_dir]
        if model_name:
            clean_mod = model_name.strip()
            if clean_mod:
                cand_under_dest = dest_dir / clean_mod
                search_roots.append(cand_under_dest)
                # If dest_dir is e.g. <SO SANH PLM-CTTT-R3>/Virgo2 and batch also has Spica parts:
                if dest_dir.parent and dest_dir.parent != dest_dir:
                    sibling_mod = dest_dir.parent / clean_mod
                    if sibling_mod != dest_dir:
                        search_roots.append(sibling_mod)

        if extra_roots:
            for r in extra_roots:
                if r and r not in search_roots:
                    search_roots.append(r)

        discovered = self.discover_machine_folders(search_roots, use_cache=use_cache)
        matches = discovered.get(code_up)
        if matches:
            return matches[0]
        return None

    def route_file(
        self,
        source_file: Path,
        dest_dir: Optional[Path] = None,
        *,
        part_code: Optional[str] = None,
        kind: Optional[str] = None,
        explicit_part_code: Optional[str] = None,
        explicit_source_type: Optional[str] = None,
        model_name: Optional[str] = None,
        known_machine_dirs: Optional[Dict[str, Path]] = None,
        workspace_roots: Optional[Sequence[Path]] = None,
        extra_roots: Optional[Sequence[Path]] = None,
        remove_outer_source: bool = True,
        use_cache: bool = False,
    ) -> BOMRouteAction:
        """Route a single PLM or R3 file into its existing <PartCode> folder safely."""
        src = Path(source_file)
        known_codes = list(known_machine_dirs.keys()) if known_machine_dirs else None
        det_part, det_kind = classify_bom_source_file(src, known_codes=known_codes)
        eff_part = normalize_10char_part_code(explicit_part_code or part_code or det_part or "")
        eff_kind = (explicit_source_type or kind or det_kind or "").strip().upper()

        merged_roots: List[Path] = []
        for r_seq in (workspace_roots, extra_roots):
            if r_seq:
                for r in r_seq:
                    if r:
                        rp = Path(r)
                        if rp not in merged_roots:
                            merged_roots.append(rp)

        eff_dest_dir = (
            Path(dest_dir)
            if dest_dir is not None
            else (merged_roots[0] if merged_roots else src.parent)
        )

        if not eff_part or eff_kind not in ("PLM", "R3"):
            return BOMRouteAction(
                part_code=eff_part or src.name,
                kind=eff_kind or "UNKNOWN",
                source_path=src,
                status="error",
                error=f"Không nhận diện được mã hàng hoặc loại BOM (PLM/R3) từ tệp '{src.name}'.",
            )

        if not src.exists() or not src.is_file():
            return BOMRouteAction(
                part_code=eff_part,
                kind=eff_kind,
                source_path=src,
                status="error",
                error=f"Tệp nguồn không tồn tại: {src}",
            )

        target_dir = self.resolve_target_folder(
            eff_part,
            eff_dest_dir,
            model_name=model_name,
            known_machine_dirs=known_machine_dirs,
            extra_roots=merged_roots,
            use_cache=use_cache,
        )

        # Rule A2: If <PartCode> folder has not been created yet, keep file at download root and report clearly.
        if target_dir is None:
            return BOMRouteAction(
                part_code=eff_part,
                kind=eff_kind,
                source_path=src,
                status="unmatched",
            )

        try:
            src_resolved = src.resolve()
            target_resolved = target_dir.resolve()
            dest_path = target_dir / src.name
            dest_resolved = dest_path.resolve()

            # Detect existing consolidated BOM output file (BOM_<Part>.xlsx / TONGHOP) for Rule A3
            bom_candidates = [
                f
                for f in target_dir.iterdir()
                if f.is_file()
                and not is_ignored_temp_file(f.name)
                and f.suffix.lower() in EXCEL_SUFFIXES
                and (f.name.upper().startswith("BOM_") or "TONGHOP" in f.name.upper())
            ]
            existing_bom = pick_latest_file(bom_candidates)

            # Find existing active files of the same kind (PLM_* or R3_*) in target_dir
            prefix = "PLM" if eff_kind == "PLM" else "R3"
            existing_same_kind = [
                f
                for f in target_dir.iterdir()
                if f.is_file()
                and not is_ignored_temp_file(f.name)
                and f.suffix.lower() in EXCEL_SUFFIXES
                and (f.name.upper().startswith(f"{prefix}_") or f.name.upper().startswith(f"{prefix}-") or f.name.upper().startswith(prefix))
                and not f.name.upper().startswith("BOM_")
                and "TONGHOP" not in f.name.upper()
            ]

            archived_paths: List[Path] = []
            ts = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")

            # Case 1: Source file is ALREADY inside target_dir
            if src_resolved == dest_resolved:
                for sibling in existing_same_kind:
                    if sibling.resolve() != src_resolved:
                        arch = self._archive_old_file(sibling, target_dir, ts)
                        if arch:
                            archived_paths.append(arch)
                return BOMRouteAction(
                    part_code=eff_part,
                    kind=eff_kind,
                    source_path=src,
                    status="updated" if archived_paths else "already_in_place",
                    target_dir=target_dir,
                    dest_path=dest_path,
                    archived_paths=archived_paths,
                    removed_outer_copy=False,
                    has_existing_bom_output=existing_bom is not None,
                    existing_bom_file=existing_bom,
                )

            # Case 2: Exact same filename & identical content already in target_dir, and no extra stale siblings
            if (
                len(existing_same_kind) == 1
                and existing_same_kind[0].resolve() == dest_resolved
                and existing_same_kind[0].stat().st_size == src.stat().st_size
                and _sha256_file(existing_same_kind[0]) == _sha256_file(src)
            ):
                removed_outer = False
                if remove_outer_source and src.parent.resolve() != target_resolved and not _is_protected_backup_path(src):
                    try:
                        src.unlink()
                        removed_outer = True
                    except OSError:
                        pass
                return BOMRouteAction(
                    part_code=eff_part,
                    kind=eff_kind,
                    source_path=src,
                    status="already_in_place",
                    target_dir=target_dir,
                    dest_path=dest_path,
                    archived_paths=[],
                    removed_outer_copy=removed_outer,
                    has_existing_bom_output=existing_bom is not None,
                    existing_bom_file=existing_bom,
                )

            # Stage new file via temporary name first so copy failures leave active files untouched,
            # and keep same-name dest_path intact until atomic replace() succeeds.
            tmp_dest = target_dir / f".~routing_{src.name}.tmp"
            try:
                shutil.copy2(str(src), str(tmp_dest))
                # Rule A3: Archive superseded PLM_*/R3_* files into <PartCode>/capnhat/old/.
                # Do NOT unlink dest_path before replace() so an AV/SMB lock cannot lose the active file.
                same_name_files: List[Path] = []
                sibling_files: List[Path] = []
                for old_f in existing_same_kind:
                    if old_f.resolve() == dest_resolved:
                        same_name_files.append(old_f)
                    else:
                        sibling_files.append(old_f)
                for old_f in same_name_files:
                    arch = self._archive_old_file(old_f, target_dir, ts, unlink_source=False)
                    if arch:
                        archived_paths.append(arch)
                tmp_dest.replace(dest_path)
                for old_f in sibling_files:
                    arch = self._archive_old_file(old_f, target_dir, ts, unlink_source=True)
                    if arch:
                        archived_paths.append(arch)
            finally:
                if tmp_dest.exists():
                    try:
                        tmp_dest.unlink()
                    except OSError:
                        pass

            # Rule A1: Remove outer duplicate copy once destination file is verified non-empty
            removed_outer = False
            if (
                remove_outer_source
                and dest_path.exists()
                and dest_path.stat().st_size > 0
                and src.parent.resolve() != target_resolved
                and not _is_protected_backup_path(src)
            ):
                try:
                    src.unlink()
                    removed_outer = True
                except OSError as rm_err:
                    logger.debug("Could not remove outer copy %s: %s", src, rm_err)

            return BOMRouteAction(
                part_code=eff_part,
                kind=eff_kind,
                source_path=src,
                status="updated" if archived_paths else "routed",
                target_dir=target_dir,
                dest_path=dest_path,
                archived_paths=archived_paths,
                removed_outer_copy=removed_outer,
                has_existing_bom_output=existing_bom is not None,
                existing_bom_file=existing_bom,
            )
        except Exception as exc:
            logger.error("Failed routing %s (%s) to %s: %s", eff_part, src, target_dir, exc)
            return BOMRouteAction(
                part_code=eff_part,
                kind=eff_kind,
                source_path=src,
                status="error",
                target_dir=target_dir,
                error=str(exc),
            )

    @staticmethod
    def _archive_old_file(
        old_file: Path,
        machine_dir: Path,
        timestamp: str,
        *,
        unlink_source: bool = True,
    ) -> Optional[Path]:
        """Archive superseded PLM_* or R3_* file into <machine_dir>/capnhat/old/ safely."""
        if not old_file.exists():
            return None
        archive_dir = machine_dir / "capnhat" / "old"
        archive_dir.mkdir(parents=True, exist_ok=True)
        cand = archive_dir / f"{old_file.stem}_{timestamp}{old_file.suffix}"
        counter = 1
        while cand.exists():
            cand = archive_dir / f"{old_file.stem}_{timestamp}_{counter}{old_file.suffix}"
            counter += 1
        shutil.copy2(str(old_file), str(cand))
        if unlink_source:
            try:
                old_file.unlink()
            except OSError as exc:
                logger.warning("Archived %s to %s but could not unlink old active file: %s", old_file, cand, exc)
        return cand

    def sync_loose_files_in_directory(
        self,
        source_dir: Path,
        workspace_roots: Optional[Sequence[Path]] = None,
        known_machine_dirs: Optional[Dict[str, Path]] = None,
        remove_outer_source: bool = True,
        dict_service: Any = None,
        include_model_subdirs: bool = False,
    ) -> BOMSyncSummary:
        """Scan source_dir (plus optional PLM/ & R3/ and 1-level model subfolders) and route loose BOM files."""
        src_path = Path(source_dir)
        roots_list = [Path(r) for r in (workspace_roots or [src_path]) if r]
        primary_root = roots_list[0] if roots_list else src_path
        return self.sync_source_to_workspace(
            src_path,
            primary_root,
            known_machine_dirs=known_machine_dirs,
            extra_roots=roots_list,
            remove_outer_source=remove_outer_source,
            dict_service=dict_service,
            include_model_subdirs=include_model_subdirs,
        )

    def sync_source_to_workspace(
        self,
        source_files_or_dir: Union[Path, Sequence[Path]],
        workspace_root: Path,
        *,
        known_machine_dirs: Optional[Dict[str, Path]] = None,
        extra_roots: Optional[Sequence[Path]] = None,
        remove_outer_source: bool = True,
        dict_service: Any = None,
        include_model_subdirs: bool = False,
    ) -> BOMSyncSummary:
        """Batch distribute loose PLM_* and R3_* files into existing <PartCode> folders."""
        self.clear_cache()
        candidates: List[Path] = []
        known_codes = list(known_machine_dirs.keys()) if known_machine_dirs else None

        if isinstance(source_files_or_dir, Path):
            s_dir = _safe_existing_dir(source_files_or_dir)
            dirs_to_scan: List[Path] = []
            if s_dir is not None:
                dirs_to_scan.extend([s_dir, s_dir / "PLM", s_dir / "R3"])
                if include_model_subdirs:
                    try:
                        with os.scandir(s_dir) as it:
                            for entry in it:
                                try:
                                    if not entry.is_dir(follow_symlinks=False):
                                        continue
                                except OSError:
                                    continue
                                dname = entry.name
                                dlow = dname.lower()
                                if (
                                    dname.startswith(".")
                                    or dlow in SKIP_TRAVERSAL_DIRS
                                    or dlow.startswith("backup_before_")
                                    or YEAR_MONTH_RE.match(dname)
                                ):
                                    continue
                                d_code = extract_part_code_from_text(dname)
                                if d_code and dname.strip().upper().startswith(d_code):
                                    continue
                                sub_p = Path(entry.path)
                                if not _is_protected_backup_path(sub_p):
                                    dirs_to_scan.append(sub_p)
                    except OSError:
                        pass
            for check_d in dirs_to_scan:
                if not safe_is_dir(check_d):
                    continue
                try:
                    for f in check_d.iterdir():
                        if f.is_file() and classify_bom_source_file(f, known_codes=known_codes)[0] is not None:
                            candidates.append(f)
                except OSError:
                    continue
        else:
            for item in source_files_or_dir:
                p = Path(item)
                if p.is_file() and classify_bom_source_file(p, known_codes=known_codes)[0] is not None:
                    candidates.append(p)

        # Sort oldest-to-newest so if multiple dated R3 files for the same part are in source,
        # the older one routes first and gets cleanly archived to capnhat/old/ when the newest routes!
        candidates.sort(key=lambda p: (p.stat().st_mtime_ns if p.exists() else 0, p.name.upper()))

        summary = BOMSyncSummary()
        for src_f in candidates:
            part, kind = classify_bom_source_file(src_f, known_codes=known_codes)
            if not part or not kind:
                continue
            mod_name: Optional[str] = None
            if dict_service is not None:
                try:
                    info = dict_service.extract_and_lookup_material(part)
                    if info and getattr(info, "machine_name", None):
                        mod_name = info.machine_name
                except Exception:
                    pass

            act = self.route_file(
                src_f,
                workspace_root,
                part_code=part,
                kind=kind,
                model_name=mod_name,
                known_machine_dirs=known_machine_dirs,
                extra_roots=extra_roots,
                remove_outer_source=remove_outer_source,
                use_cache=True,
            )
            summary.record(act)

        return summary
