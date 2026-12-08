# SSBOM Manager — Workspace Engineering Rules

Project-specific invariants for `d:\Sandbox\pm_sosanhbom`. No YAML frontmatter (directory-scoped always-on rule).

## 1. PyQt6 Tables & Dialog Lifecycle
- **Preserve server-side / priority sort order in `QTableWidget`:** Whenever a table is pre-sorted by severity or score (e.g., `NG` rows first, highest-discrepancy member first), call `table.horizontalHeader().setSortIndicator(-1, Qt.SortOrder.AscendingOrder)` before `table.setSortingEnabled(True)` so Qt does not silently reverse-sort Column 0 (`Z -> A`) on load or re-render.
- **Disconnect global signals on close:** Any `QDialog` / widget connecting to `get_theme_manager().theme_changed` MUST safely disconnect it inside `closeEvent()`.
- **Separate sentinel keys from localized labels:** Never compare or export UI display text for sentinel values (such as unassigned member keys); store canonical keys in `Qt.ItemDataRole.UserRole` and convert via a display helper for rendering, clipboard messages, and row restoration.

## 2. Comparison UI & Domain Invariants
- **Exact 1-to-1 component `part_code` matching:** Never introduce heuristic prefix aliasing between prototype `T...` and mass-production `3...` component part numbers during BOM/R3/Rev List reconciliation. Prefix mapping (`110... <-> T10...`, `120... <-> T20...`) is strictly for finished-machine variant column matching in Rev List matrices.
- **Active baseline indicator over duplicate columns:** When users toggle which reference column is compared (`先行組立 Rev` vs `本生産 Rev`), mark the active source column header with `★` and subtle accent highlighting instead of adding a redundant computed target column.

## 3. Excel COM & OpenPyXL Parity
- **24-bit BGR conversion for Windows Excel COM:** Windows Excel COM `.Interior.Color` and `.Font.Color` use `0xBBGGRR`, NOT RGB. Always convert `#RRGGBB` hex colors through a helper (`(b << 16) | (g << 8) | r`) before assigning Excel COM color properties.
- **1-to-1 coordinate parity between COM & OpenPyXL writers:** Injected summary rows (Row 2 KPI labels/formulas) and `AutoFilter` / `ConditionalFormatting` ranges must stay column-aligned across both Excel COM and `openpyxl` fallback paths. Also include `src/core/*` and `src/gui/*` new modules in `pm_sosanhbom.spec` `hidden_imports` before packaging.

## 4. Trilingual Docs & Pre-Release Gates
- **Always validate HTML guide links:** After editing any of `docs/HUONG_DAN_SU_DUNG*.md`, run `python scripts/build_html_guide.py` and verify `broken_links=0` across all three languages (`vi`, `ja`, `zh`) before running `scripts/package_app.py`.
- **Pre-package checks:** Run `python scripts/audit_i18n_coverage.py` (`0` hardcoded findings, 1-to-1 key parity across `locales/{vi,ja,zh}.json`) and the targeted `pytest` suite (`QT_QPA_PLATFORM=offscreen`) before building `.mpupdate` / `.mpdelta` / Inno Setup releases.
