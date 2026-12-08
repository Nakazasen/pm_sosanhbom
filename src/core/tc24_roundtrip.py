"""Shared Siemens Teamcenter 2412 RoundTripExport XML filter and header resolvers.

Reads `customXml/item*.xml` (`<RoundTripExport>`) inside TC2412 Excel exports to
explicitly exclude `ObjectData[@type="Cm0RemovedLine"]` occurrences using a
3-tier verification strategy against stale `customXml` and UID collisions.
"""

from __future__ import annotations

from dataclasses import dataclass, field
import io
import logging
import math
import numbers
from pathlib import Path
import re
from typing import Any, NamedTuple, Sequence
import xml.etree.ElementTree as ET
import zipfile

logger = logging.getLogger(__name__)

_KNOWN_OBJECT_TYPES = frozenset({"BOMLine", "Cm0RemovedLine"})
_REMOVED_OBJECT_TYPE = "Cm0RemovedLine"
_UNSAFE_XML_DECL_RE = re.compile(rb"<!(?:DOCTYPE|ENTITY)\b", re.IGNORECASE)
_ROUNDTRIP_ROOT_RE = re.compile(rb"<(?:[A-Za-z_][\w.-]*:)?RoundTripExport(?:\s|>|/)")
_LEVEL_HEADER_ALIASES = frozenset(
    {"level", "lv", "bomlevel", "bom_level", "cap", "capdo", "cấp", "cấpđộ"}
)
_RECOGNIZED_HEADER_TOKENS = frozenset(
    {"level", "tcuid", "name", "item id", "revision name", "parts text", "item name"}
)
_NON_WORD_RE = re.compile(r"[^\w]", re.UNICODE)
_PANDAS_DUP_SUFFIX_RE = re.compile(r"\.\d+$")


@dataclass
class TC24RemovedRowsResult:
    """Result metadata from scanning a TC2412 RoundTripExport workbook."""

    removed_excel_rows: set[int] = field(default_factory=set)
    total_objects: int = 0
    cm0_count: int = 0
    subtree_cascaded_count: int = 0
    unknown_types: dict[str, int] = field(default_factory=dict)
    match_mode: str = "none"
    warning: str | None = None
    header_row_idx: int = 0


class _RoundTripObject(NamedTuple):
    obj_type: str
    uid: str
    item_name: str
    rev_name: str
    bl_level: int | None


def _is_nan_float(val: Any) -> bool:
    return isinstance(val, float) and math.isnan(val)


def _is_cell_empty(val: Any) -> bool:
    if val is None or _is_nan_float(val):
        return True
    if isinstance(val, str):
        return val.strip() == ""
    return False


def _is_row_empty(row: Sequence[Any]) -> bool:
    if not row:
        return True
    return all(_is_cell_empty(v) for v in row)


def _clean_cell_str(val: Any) -> str:
    if val is None or _is_nan_float(val):
        return ""
    if isinstance(val, float) and math.isfinite(val) and val.is_integer():
        return str(int(val))
    return str(val).strip()


def is_tc24_row_empty(row: Sequence[Any]) -> bool:
    """Return True when every cell in `row` is None, NaN, or blank whitespace."""
    return _is_row_empty(row)


def parse_tc24_level_int(val: Any) -> int | None:
    """Parse an integer BOM level from cell/XML values, rejecting bool, NaN/inf, and non-integers."""
    if val is None or isinstance(val, bool):
        return None
    if isinstance(val, numbers.Integral):
        return int(val)
    if isinstance(val, float):
        if not math.isfinite(val) or not val.is_integer():
            return None
        return int(val)
    text = str(val).strip()
    if not text:
        return None
    cleaned = text.lstrip(".").strip()
    if not cleaned:
        return None
    try:
        return int(cleaned)
    except ValueError:
        try:
            fval = float(cleaned)
            if math.isfinite(fval) and fval.is_integer():
                return int(fval)
        except ValueError:
            pass
        return None


_parse_level_int = parse_tc24_level_int


def _normalize_level_header(header: Any) -> str:
    """Normalize a header token for level matching (including pandas 'Level.1' suffixes)."""
    if header is None or _is_nan_float(header):
        return ""
    text = str(header).strip().lower()
    text = _PANDAS_DUP_SUFFIX_RE.sub("", text)
    return _NON_WORD_RE.sub("", text)


def find_header_index_by_priority(
    headers: Sequence[Any],
    candidates: Sequence[str],
    default_idx: int | None = None,
) -> int | None:
    """Find the first 0-based column index matching candidates in strict priority order.

    Iterates `candidates` in the outer loop so higher-priority headers (e.g. 'revision name')
    always win over lower-priority headers located further left (e.g. 'id').
    """
    norm_headers = [
        str(val).strip().lower() if val is not None and not _is_nan_float(val) else ""
        for val in headers
    ]
    for cand in candidates:
        target = cand.strip().lower()
        if not target:
            continue
        for idx, nh in enumerate(norm_headers):
            if nh == target:
                return idx
    return default_idx


def is_level_header_column(header: Any) -> bool:
    """Return True if a header cell matches a known BOM level alias (including pandas '.1' suffix)."""
    return _normalize_level_header(header) in _LEVEL_HEADER_ALIASES


def count_level_header_columns(headers: Sequence[Any]) -> int:
    """Return the count of header columns matching known BOM level aliases."""
    return sum(1 for h in headers if is_level_header_column(h))


def resolve_tc24_level_col(
    headers: Sequence[Any],
    data_rows: Sequence[Sequence[Any]],
    is_27_col: bool = False,
    default_idx: int = 1,
) -> int:
    """Resolve the active BOM level column index when duplicate 'Level' headers exist.

    Teamcenter 2412 24-column exports emit duplicate ('Level', 'Level') headers where
    Col A is often blank (`None`) and Col B (`bl_level_starting_0`) holds integer levels.
    Scores candidate columns over up to 50 non-empty data rows; ties prefer the later column.
    """
    candidate_indices = [
        idx for idx, h in enumerate(headers) if _normalize_level_header(h) in _LEVEL_HEADER_ALIASES
    ]
    if not candidate_indices:
        return 0 if (is_27_col and default_idx == 1) else default_idx
    if len(candidate_indices) == 1:
        return candidate_indices[0]

    sampled_rows: list[Sequence[Any]] = []
    for row in data_rows:
        if _is_row_empty(row):
            continue
        sampled_rows.append(row)
        if len(sampled_rows) >= 50:
            break

    best_idx = candidate_indices[-1]
    best_score = -1
    for col_idx in candidate_indices:
        score = 0
        for row in sampled_rows:
            if col_idx < len(row) and _parse_level_int(row[col_idx]) is not None:
                score += 1
        # Use >= so ties prefer the later column (Col B = bl_level_starting_0 over Col A)
        if score >= best_score:
            best_score = score
            best_idx = col_idx

    return best_idx


def _find_roundtrip_xml_member(zf: zipfile.ZipFile) -> str | None:
    """Locate any `customXml/item*.xml` member containing `<RoundTripExport`."""
    for name in sorted(zf.namelist()):
        low = name.lower().replace("\\", "/")
        if not low.startswith("customxml/item") or not low.endswith(".xml"):
            continue
        if "_rels/" in low or "props" in low.rsplit("/", 1)[-1]:
            continue
        try:
            with zf.open(name, "r") as fp:
                head = fp.read(4096)
                if b"<RoundTripExport" in head or b":RoundTripExport" in head:
                    return name
                if _UNSAFE_XML_DECL_RE.search(head):
                    more = fp.read(61440)
                    combined = head + more
                    if b"<RoundTripExport" in combined or b":RoundTripExport" in combined:
                        return name
        except Exception:
            continue
    return None


def _strip_ns(tag: str) -> str:
    if "}" in tag:
        return tag.rsplit("}", 1)[-1]
    return tag


def _parse_roundtrip_objects(
    raw_bytes: bytes,
) -> tuple[list[_RoundTripObject], int, dict[str, int], str | None]:
    """Stream-parse `<ObjectData>` entries and `<startingRow>` from RoundTripExport XML.

    Blocks DTD/ENTITY declarations before XML parsing and avoids reading `ObjectData/@level`
    (which is blank `""` in ~32% of real TC24 exports).
    """
    root_match = _ROUNDTRIP_ROOT_RE.search(raw_bytes)
    if root_match is not None:
        # In XML grammar, DOCTYPE/ENTITY declarations may only appear in the prolog before the root tag.
        prefix = raw_bytes[: root_match.start()]
    else:
        prefix = raw_bytes[: min(len(raw_bytes), 65536)]
    if _UNSAFE_XML_DECL_RE.search(prefix):
        return (
            [],
            1,
            {},
            "Blocked unsafe XML declaration (DOCTYPE/ENTITY) in RoundTripExport metadata.",
        )

    objects: list[_RoundTripObject] = []
    starting_row = 1
    unknown_types: dict[str, int] = {}

    root_elem: ET.Element | None = None
    in_object_data = False
    cur_item_name = ""
    cur_rev_name = ""
    cur_bl_level: int | None = None

    try:
        for event, elem in ET.iterparse(io.BytesIO(raw_bytes), events=("start", "end")):
            tag = _strip_ns(elem.tag)
            if event == "start":
                if root_elem is None:
                    root_elem = elem
                elif tag == "ObjectData":
                    in_object_data = True
                    cur_item_name = ""
                    cur_rev_name = ""
                    cur_bl_level = None
            else:
                if tag == "PropertyData" and in_object_data:
                    prop_name = elem.attrib.get("propertyrealName", "")
                    prop_val = elem.attrib.get("value", "")
                    if prop_name == "bl_item_object_name" and prop_val:
                        cur_item_name = prop_val.strip()
                    elif prop_name == "bl_rev_object_name" and prop_val:
                        cur_rev_name = prop_val.strip()
                    elif prop_name == "bl_level_starting_0" and prop_val != "":
                        cur_bl_level = _parse_level_int(prop_val)
                    elem.clear()
                elif tag == "ObjectData":
                    obj_type = (elem.attrib.get("type") or "").strip()
                    uid = (elem.attrib.get("uid") or "").strip()
                    objects.append(
                        _RoundTripObject(obj_type, uid, cur_item_name, cur_rev_name, cur_bl_level)
                    )
                    if obj_type not in _KNOWN_OBJECT_TYPES:
                        unknown_types[obj_type] = unknown_types.get(obj_type, 0) + 1
                    in_object_data = False
                    elem.clear()
                    if root_elem is not None:
                        root_elem.clear()
                elif tag == "startingRow":
                    raw_sr = (elem.text or "").strip()
                    try:
                        parsed_sr = int(raw_sr)
                        if parsed_sr >= 1:
                            starting_row = parsed_sr
                    except ValueError:
                        pass
                    elem.clear()
    except ET.ParseError as exc:
        return [], 1, {}, f"Malformed RoundTripExport XML: {exc}"

    return objects, starting_row, unknown_types, None


def _load_first_sheet_rows(excel_path: Path) -> list[list[Any]]:
    """Read all rows from the first worksheet with `reset_dimensions()` for TC24 `<dimension ref='A1'/>`."""
    import openpyxl

    wb = openpyxl.load_workbook(str(excel_path), read_only=True, data_only=True)
    try:
        ws = wb.worksheets[0] if wb.worksheets else wb.active
        if ws is None:
            return []
        if hasattr(ws, "reset_dimensions"):
            ws.reset_dimensions()
        return [list(r) for r in ws.iter_rows(values_only=True)]
    finally:
        wb.close()


def _row_has_recognized_headers(row: Sequence[Any]) -> bool:
    for cell in row:
        if cell is None or _is_nan_float(cell):
            continue
        if str(cell).strip().lower() in _RECOGNIZED_HEADER_TOKENS:
            return True
    return False


def _build_tier3_verify_indices(objects: Sequence[_RoundTripObject]) -> list[int]:
    """Select all Cm0RemovedLine rows, their immediate neighbors, and head/mid/tail BOMLine samples."""
    n = len(objects)
    indices: set[int] = set()
    non_cm0: list[int] = []

    for i, obj in enumerate(objects):
        if obj.obj_type == _REMOVED_OBJECT_TYPE:
            indices.add(i)
            if i > 0:
                indices.add(i - 1)
            if i + 1 < n:
                indices.add(i + 1)
        else:
            non_cm0.append(i)

    if len(non_cm0) <= 15:
        indices.update(non_cm0)
    else:
        indices.update(non_cm0[:5])
        mid_start = max(0, (len(non_cm0) // 2) - 2)
        indices.update(non_cm0[mid_start : mid_start + 5])
        indices.update(non_cm0[-5:])

    return sorted(indices)


def _cascade_removed_subtrees(
    removed_excel_rows: set[int],
    trimmed_rows: Sequence[Sequence[Any]],
    data_start_0based: int,
    lvl_col: int | None,
    *,
    sheet_uids: Sequence[str] | None = None,
    match_mode: str = "tcuid_positional",
    pure_cm0_uids: set[str] | None = None,
) -> int:
    """Cascade removal to descendant rows of removed `Cm0RemovedLine` parents.

    - In `tcuid_unique_only` (Tier 2), sheet row order is untrusted (may be sorted/reordered in
      Excel), so cascading NEVER relies on positional `level > parent_level`; it only cascades
      strict hierarchical `:`-delimited `TCUID` descendants of `pure_cm0_uids`.
    - In `tcuid_positional` (Tier 1) and `positional_verified` (Tier 3), cascades DFS children
      with `level > parent_level`, and when hierarchical `:`-delimited `TCUID`s are available on
      both parent and candidate child, requires `child_uid.startswith(parent_uid + ":")` so an
      interleaved `Cm0RemovedLine` never deletes an adjacent assembly's live children.
    """
    if not removed_excel_rows:
        return 0

    if match_mode == "tcuid_unique_only":
        if not sheet_uids or not pure_cm0_uids:
            return 0
        prefixes = tuple(f"{u}:" for u in pure_cm0_uids if u)
        if not prefixes:
            return 0
        cascaded = 0
        for i, s_uid in enumerate(sheet_uids):
            if not s_uid or ":" not in s_uid:
                continue
            excel_row = data_start_0based + 1 + i
            if excel_row in removed_excel_rows:
                continue
            if s_uid.startswith(prefixes):
                removed_excel_rows.add(excel_row)
                cascaded += 1
        return cascaded

    if lvl_col is None:
        return 0

    cascaded = 0
    cascade_parent_lvl: int | None = None
    cascade_parent_uid: str = ""

    for i, row in enumerate(trimmed_rows):
        excel_row = data_start_0based + 1 + i
        row_lvl = _parse_level_int(row[lvl_col]) if lvl_col < len(row) else None
        row_uid = sheet_uids[i] if (sheet_uids is not None and i < len(sheet_uids)) else ""

        if cascade_parent_lvl is not None:
            if row_lvl is not None and row_lvl > cascade_parent_lvl:
                # Guard against deleting live children from a sibling assembly when hierarchical UIDs disagree
                if (
                    cascade_parent_uid
                    and row_uid
                    and ":" in row_uid
                    and (":" in cascade_parent_uid or cascade_parent_lvl == 0)
                    and not row_uid.startswith(cascade_parent_uid + ":")
                ):
                    cascade_parent_lvl = None
                    cascade_parent_uid = ""
                else:
                    if excel_row not in removed_excel_rows:
                        removed_excel_rows.add(excel_row)
                        cascaded += 1
                    continue
            else:
                cascade_parent_lvl = None
                cascade_parent_uid = ""

        if excel_row in removed_excel_rows and row_lvl is not None:
            cascade_parent_lvl = row_lvl
            cascade_parent_uid = row_uid

    return cascaded


def extract_tc24_removed_row_indices(
    excel_path: str | Path,
    sheet_rows: Sequence[Sequence[Any]] | None = None,
    header_row_idx: int = 0,
    lvl_col: int | None = None,
) -> TC24RemovedRowsResult:
    """Identify 1-based Excel row numbers corresponding to TC2412 `Cm0RemovedLine` entries.

    Applies 3-tier verification to protect against stale `customXml` saved by desktop Excel
    and UID collisions:
      1. `tcuid_positional`: exact row count + 100% positional TCUID match.
      2. `tcuid_unique_only`: TCUID column present with row shift; removes only `cm0_uids - non_cm0_uids`.
      3. `positional_verified`: no TCUID column; exact row count + 100% `(item_id, level)` verification
         against XML `<PropertyData>` across all `Cm0RemovedLine` rows, neighbors, and BOMLine samples.
         Otherwise fails closed with `match_mode="skipped_stale"`.
    """
    path = Path(excel_path)
    if not path.is_file() or not zipfile.is_zipfile(path):
        return TC24RemovedRowsResult()

    try:
        with zipfile.ZipFile(path, "r") as zf:
            member = _find_roundtrip_xml_member(zf)
            if member is None:
                return TC24RemovedRowsResult()
            raw_xml = zf.read(member)
    except Exception as exc:
        warn = f"Failed reading RoundTripExport XML from '{path.name}': {exc}"
        logger.warning(warn)
        return TC24RemovedRowsResult(match_mode="skipped_stale", warning=warn)

    objects, starting_row, unknown_types, parse_warn = _parse_roundtrip_objects(raw_xml)
    if parse_warn is not None:
        logger.warning("%s (%s)", parse_warn, path.name)
        return TC24RemovedRowsResult(match_mode="skipped_stale", warning=parse_warn)

    if unknown_types:
        logger.warning(
            "TC24 RoundTripExport in '%s' contains unknown ObjectData types (kept untouched): %s",
            path.name,
            unknown_types,
        )

    total_objects = len(objects)
    cm0_count = sum(1 for o in objects if o.obj_type == _REMOVED_OBJECT_TYPE)
    if cm0_count == 0:
        return TC24RemovedRowsResult(
            total_objects=total_objects,
            cm0_count=0,
            unknown_types=unknown_types,
            match_mode="none",
        )

    if sheet_rows is None:
        try:
            sheet_rows = _load_first_sheet_rows(path)
        except Exception as exc:
            warn = f"Failed loading worksheet rows for TC24 verification in '{path.name}': {exc}"
            logger.warning(warn)
            return TC24RemovedRowsResult(
                total_objects=total_objects,
                cm0_count=cm0_count,
                unknown_types=unknown_types,
                match_mode="skipped_stale",
                warning=warn,
            )

    eff_header_idx = header_row_idx
    if (
        header_row_idx == 0
        and starting_row > 1
        and len(sheet_rows) >= starting_row
        and not _row_has_recognized_headers(sheet_rows[0])
        and _row_has_recognized_headers(sheet_rows[starting_row - 1])
    ):
        eff_header_idx = starting_row - 1

    if eff_header_idx < 0 or eff_header_idx >= len(sheet_rows):
        warn = (
            f"Header row index {eff_header_idx} out of range for '{path.name}' "
            f"(rows={len(sheet_rows)}); skipping Cm0RemovedLine removal."
        )
        logger.warning(warn)
        return TC24RemovedRowsResult(
            total_objects=total_objects,
            cm0_count=cm0_count,
            unknown_types=unknown_types,
            match_mode="skipped_stale",
            warning=warn,
        )

    headers = sheet_rows[eff_header_idx]
    data_start = eff_header_idx + 1
    raw_data_rows = sheet_rows[data_start:]

    trimmed_len = len(raw_data_rows)
    while trimmed_len > 0 and _is_row_empty(raw_data_rows[trimmed_len - 1]):
        trimmed_len -= 1
    trimmed_rows = raw_data_rows[:trimmed_len]

    norm_headers = [
        str(c).strip().lower() for c in headers if c is not None and not _is_nan_float(c)
    ]
    is_27_col = len(headers) >= 25 and (
        "revision name" in norm_headers or "assembly indicator" in norm_headers
    )
    tcuid_col = find_header_index_by_priority(headers, ("tcuid",), None)
    if lvl_col is not None:
        resolved_lvl_col: int | None = lvl_col
    elif count_level_header_columns(headers) > 0:
        resolved_lvl_col = resolve_tc24_level_col(
            headers,
            trimmed_rows,
            is_27_col=is_27_col,
            default_idx=0 if is_27_col else 1,
        )
    else:
        resolved_lvl_col = None

    item_id_col = find_header_index_by_priority(
        headers,
        ("item id", "part number", "parts no", "revision name", "name", "id"),
        None,
    )

    removed_rows: set[int] = set()
    pure_cm0_uids: set[str] = set()
    match_mode = "skipped_stale"
    warning_msg: str | None = None

    sheet_uids: list[str] = []
    populated_uid_count = 0
    if tcuid_col is not None:
        for row in trimmed_rows:
            uid_val = _clean_cell_str(row[tcuid_col]) if tcuid_col < len(row) else ""
            sheet_uids.append(uid_val)
            if uid_val:
                populated_uid_count += 1

    if tcuid_col is not None and populated_uid_count > 0:
        # Tier 1: exact positional TCUID alignment (safe even with BOMLine-BOMLine UID collisions)
        positional_ok = len(trimmed_rows) == total_objects
        if positional_ok:
            for i, obj in enumerate(objects):
                s_uid = sheet_uids[i]
                if s_uid != obj.uid:
                    positional_ok = False
                    break

        if positional_ok:
            match_mode = "tcuid_positional"
            for i, obj in enumerate(objects):
                if obj.obj_type == _REMOVED_OBJECT_TYPE:
                    removed_rows.add(data_start + 1 + i)
        else:
            # Tier 2: shifted/edited sheet with TCUID intact -> remove only non-colliding Cm0 UIDs
            cm0_uids = {o.uid for o in objects if o.obj_type == _REMOVED_OBJECT_TYPE and o.uid}
            non_cm0_uids = {o.uid for o in objects if o.obj_type != _REMOVED_OBJECT_TYPE and o.uid}
            pure_cm0_uids = cm0_uids - non_cm0_uids
            colliding_uids = cm0_uids & non_cm0_uids

            for i, s_uid in enumerate(sheet_uids):
                if s_uid and s_uid in pure_cm0_uids:
                    removed_rows.add(data_start + 1 + i)

            match_mode = "tcuid_unique_only"
            warning_msg = (
                f"TC24 customXml row alignment mismatch in '{path.name}' "
                f"(sheet_rows={len(trimmed_rows)}, xml_objects={total_objects}); "
                f"applied unique-TCUID fallback (removed={len(removed_rows)}, "
                f"skipped_colliding_uids={len(colliding_uids)})."
            )
            logger.warning(warning_msg)
    else:
        # Tier 3: TCUID column missing or blank -> strict positional verification or fail-closed
        if len(trimmed_rows) != total_objects:
            warning_msg = (
                f"Stale TC24 customXml in '{path.name}' without TCUID column "
                f"(sheet_rows={len(trimmed_rows)} != xml_objects={total_objects}); "
                "skipped Cm0RemovedLine removal (fail-closed)."
            )
            logger.warning(warning_msg)
        elif item_id_col is None or resolved_lvl_col is None:
            warning_msg = (
                f"Cannot verify TC24 customXml in '{path.name}' without TCUID column "
                f"(item_id_col={item_id_col}, lvl_col={resolved_lvl_col}); "
                "skipped Cm0RemovedLine removal (fail-closed)."
            )
            logger.warning(warning_msg)
        else:
            verify_indices = _build_tier3_verify_indices(objects)
            item_hdr_low = _clean_cell_str(headers[item_id_col]).lower()
            prefer_rev_name = item_hdr_low == "revision name"
            mismatch_detail: str | None = None
            for i in verify_indices:
                obj = objects[i]
                row = trimmed_rows[i]
                s_item = _clean_cell_str(row[item_id_col]) if item_id_col < len(row) else ""
                s_lvl = _parse_level_int(row[resolved_lvl_col]) if resolved_lvl_col < len(row) else None
                expected_item = (
                    (obj.rev_name or obj.item_name)
                    if prefer_rev_name
                    else (obj.item_name or obj.rev_name)
                )
                if not expected_item or s_item != expected_item:
                    mismatch_detail = (
                        f"row {data_start + 1 + i} item_id mismatch "
                        f"(sheet={s_item!r}, xml={expected_item!r})"
                    )
                    break
                if obj.bl_level is None or s_lvl != obj.bl_level:
                    mismatch_detail = (
                        f"row {data_start + 1 + i} level mismatch "
                        f"(sheet={s_lvl!r}, xml={obj.bl_level!r})"
                    )
                    break

            if mismatch_detail is not None:
                warning_msg = (
                    f"Stale TC24 customXml in '{path.name}' without TCUID column "
                    f"({mismatch_detail}); skipped Cm0RemovedLine removal (fail-closed)."
                )
                logger.warning(warning_msg)
            else:
                match_mode = "positional_verified"
                for i, obj in enumerate(objects):
                    if obj.obj_type == _REMOVED_OBJECT_TYPE:
                        removed_rows.add(data_start + 1 + i)

    cascaded_count = _cascade_removed_subtrees(
        removed_rows,
        trimmed_rows,
        data_start_0based=data_start,
        lvl_col=resolved_lvl_col,
        sheet_uids=sheet_uids if (tcuid_col is not None and populated_uid_count > 0) else None,
        match_mode=match_mode,
        pure_cm0_uids=pure_cm0_uids if match_mode == "tcuid_unique_only" else None,
    )

    return TC24RemovedRowsResult(
        removed_excel_rows=removed_rows,
        total_objects=total_objects,
        cm0_count=cm0_count,
        subtree_cascaded_count=cascaded_count,
        unknown_types=unknown_types,
        match_mode=match_mode,
        warning=warning_msg,
        header_row_idx=eff_header_idx,
    )


def filter_tc24_removed_rows(
    excel_path: str | Path,
    raw_rows: Sequence[Sequence[Any]],
    header_row_idx: int = 0,
    lvl_col: int | None = None,
) -> tuple[list[list[Any]], TC24RemovedRowsResult]:
    """Return `raw_rows` with verified TC2412 `Cm0RemovedLine` rows excluded."""
    res = extract_tc24_removed_row_indices(
        excel_path,
        sheet_rows=raw_rows,
        header_row_idx=header_row_idx,
        lvl_col=lvl_col,
    )
    if not res.removed_excel_rows:
        return [list(r) for r in raw_rows], res
    filtered = [
        list(row)
        for idx_0, row in enumerate(raw_rows)
        if (idx_0 + 1) not in res.removed_excel_rows
    ]
    return filtered, res


def filter_tc24_removed_dataframe(
    excel_path: str | Path,
    df: Any,
    header_row_idx: int | None = None,
) -> tuple[Any, TC24RemovedRowsResult]:
    """Filter verified TC2412 `Cm0RemovedLine` rows from a DataFrame loaded via `pd.read_excel()`.

    When `header_row_idx` is omitted and the XML declares `<startingRow>` > 1, automatically
    aligns both default `pd.read_excel(path)` (`header=0`, row base 2) and
    `pd.read_excel(path, header=startingRow - 1)` (row base `startingRow + 1`).
    """
    if df is None or getattr(df, "empty", True):
        return df, TC24RemovedRowsResult()

    requested_hdr = 0 if header_row_idx is None else header_row_idx
    res = extract_tc24_removed_row_indices(excel_path, sheet_rows=None, header_row_idx=requested_hdr)
    if not res.removed_excel_rows:
        return df, res

    if header_row_idx is not None:
        row_base = header_row_idx + 2
    elif res.header_row_idx > 0 and _row_has_recognized_headers(list(getattr(df, "columns", ()))):
        row_base = res.header_row_idx + 2
    else:
        row_base = 2

    keep_mask: list[bool] = []
    for pos, idx_val in enumerate(df.index):
        if isinstance(idx_val, numbers.Integral) and not isinstance(idx_val, bool):
            excel_row = int(idx_val) + row_base
        else:
            try:
                excel_row = int(idx_val) + row_base if str(idx_val).isdigit() else pos + row_base
            except Exception:
                excel_row = pos + row_base
        keep_mask.append(excel_row not in res.removed_excel_rows)

    filtered_df = df.loc[keep_mask].reset_index(drop=True)
    return filtered_df, res
