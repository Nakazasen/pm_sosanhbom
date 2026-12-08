# Step 4 Kanban, Batch BOM Generation & `form_ssbom.xlsm` Implementation Plan

> **For agentic workers:** Follow `executing-plans` inline execution task-by-task with TDD and verification at every step.

**Goal:** Upgrade Step 4 ("So sánh BOM Tổng & Báo cáo") with a 2-column Kanban status board, fast live search + quick actions, multi-select batch Master BOM generation, selectable `form_ssbom.xlsm` (default) vs Modern Python form modes, full `InheritanceEngine` compatibility, and package/publish release **v1.2.0** to LAN.

**Architecture:**
- `src/reporting/form_ssbom_builder.py`: Dedicated `FormSsbomTemplateBuilder` + `FormSsbomBatchSession` that populates the PE standard macro-enabled template (`form_ssbom.xlsm` from UNC or bundled fallback) via isolated `DispatchEx("Excel.Application")` with PivotTable construction/refresh, plus a deterministic `openpyxl(keep_vba=True)` fallback when Excel COM is disabled or raw test stubs are passed.
- `src/core/inheritance_engine.py`: Auto-detects `form_ssbom.xlsm` layout during `update_workbook_with_inheritance` (PLM) and `update_r3_in_workbook` (R3) so formulas (`PLM!N`, `R3!T11:U`), 17-column CS12 alignment, and PivotTables (`pivot_table_plm`, `PivotTable3`) remain 100% intact.
- `src/gui/leader_view.py`: Upgrades `Step4ComparisonReportingWidget` (Section 4.1) with search & batch toolbar, form mode radio group + template browser, 2-column Kanban board (`BomKanbanCardWidget`), searchable `QCompleter` on `combo_active_machine`, and `BatchMasterBomWorker(QThread)` while preserving synchronous `generate_master_bom_file()` backward compatibility.
- `locales/{vi,ja,zh}.json`: Full 1-to-1 trilingual key parity with zero hardcoded UI strings.

---

### Task 1: Create `src/reporting/form_ssbom_builder.py` & Unit Tests
- **Files:**
  - Create: `src/reporting/form_ssbom_builder.py`
  - Create: `tests/unit/test_form_ssbom_builder.py`
- **Steps:**
  1. Write failing unit tests in `tests/unit/test_form_ssbom_builder.py` covering:
     - `resolve_form_ssbom_template()` fallback order (custom path -> UNC -> bundled `form_ssbom.xlsm`).
     - `collect_machine_member_payload()` merging `<m_dir>/phutrach/*.xls*` and `<m_dir>/*.xls*` (preferring `<m_dir>/` on duplicate stem), extracting `CTTT` (`A..F`, `O -> Q`), `MSI` (rows `2..36` cols `A,B,D..J,L`), and `Label_7980_7990` (`A..F` -> `A49+`, `G..L` -> `G49+`).
     - Headless build (`SSBOM_DISABLE_EXCEL_COM=1`) producing valid `.xlsm` (`vbaProject.bin` preserved, 7 sheets, `CTTT` formulas intact, `PLM!N` / `PLM!T:U` / `R3!W:X` / `CTTT_Total!A:B` populated, backup on overwrite, raw/member file archiving).
     - Real Excel COM smoke test (when COM enabled) verifying `pivot_table_plm`, `PivotTable3`, `ピボットテーブル1`, and `CTTT` `VLOOKUP` values evaluate cleanly with zero `#REF!`/`#NAME?`.
  2. Implement `src/reporting/form_ssbom_builder.py`.
  3. Run `pytest tests/unit/test_form_ssbom_builder.py -v` and confirm PASS.

### Task 2: Upgrade `src/core/inheritance_engine.py` for `form_ssbom.xlsm` Layout
- **Files:**
  - Modify: `src/core/inheritance_engine.py`
  - Test: `tests/unit/test_inheritance_engine.py` & `tests/unit/test_form_ssbom_builder.py`
- **Steps:**
  1. Add unit tests verifying `update_workbook_with_inheritance` (PLM) and `update_r3_in_workbook` (R3) on a `form_ssbom.xlsm`-generated workbook preserve `PLM!N` (`=VLOOKUP(C{r},CTTT!C:E,3,0)`), `R3!A1:Q` CS12 layout + `T11:U` formulas + `PivotTable3`, and archive old sheets (`PLM_old`, `R3_old`).
  2. Implement `_is_legacy_form_ssbom_workbook()`, `PLM!N` formula preservation in `_build_plm_rows()`, numeric conversion in Excel COM update, and legacy CS12 R3 sheet update (`capnhat_R3` parity) in `src/core/inheritance_engine.py`.
  3. Run `pytest tests/unit/test_inheritance_engine.py tests/unit/test_bom_update_xlsm_preservation.py tests/unit/test_form_ssbom_builder.py -v`.

### Task 3: Add Trilingual Localization Keys (`vi`, `ja`, `zh`)
- **Files:**
  - Modify: `locales/vi.json`, `locales/ja.json`, `locales/zh.json`
- **Steps:**
  1. Add all new `leader.step4.*` keys for Kanban columns, cards, search box, batch selection buttons, form mode radio buttons, template browser, progress bar, overwrite dialog, and batch summary dialog across `vi.json`, `ja.json`, and `zh.json`.
  2. Run `pytest tests/unit/test_ui_i18n.py -k "parity" -v` to confirm 1-to-1 key parity.

### Task 4: Upgrade `Step4ComparisonReportingWidget` in `src/gui/leader_view.py`
- **Files:**
  - Modify: `src/gui/leader_view.py`
  - Create: `tests/unit/test_step4_kanban_batch.py`
- **Steps:**
  1. Write unit tests in `tests/unit/test_step4_kanban_batch.py` testing:
     - Kanban scan categorizing machines into Pending vs Created columns with accurate badges (`PLM`, `R3`, `PT`).
     - Live search filtering both Kanban columns and `QCompleter` on `combo_active_machine`.
     - Multi-select actions (`Chọn tất cả`, `Bỏ chọn`, `Chọn chưa có BOM`), card click activating machine, quick open buttons.
     - Form mode toggle (`legacy_form_ssbom` default vs `modern_python`) and custom template path persistence in isolated `settings.json`.
     - Batch generation (`BatchMasterBomWorker` & overwrite modes: Overwrite All / Only Missing / Skip missing inputs) + backward compatibility with `tests/unit/test_leader_view.py`.
  2. Implement `MachineKanbanStatus`, `BomKanbanCardWidget`, `BatchMasterBomWorker`, and upgraded `Step4ComparisonReportingWidget` in `src/gui/leader_view.py` using `t(...)` for every UI string.
  3. Run `pytest tests/unit/test_step4_kanban_batch.py tests/unit/test_leader_view.py tests/unit/test_ui_i18n.py -v`.

### Task 5: Full Test Suite & Real-Excel End-to-End Verification
- **Steps:**
  1. Run full unit test suite (`$env:SSBOM_DISABLE_EXCEL_COM='1'; pytest tests/unit -q`) to confirm 100% pass with zero regressions.
  2. Run `scripts/audit_i18n_coverage.py` check.
  3. Run a real Excel COM verification test on an isolated temp copy of real BOM data (never touching production UNC files) to verify PivotTables and formulas in Excel.

### Task 6: Bump Version to `1.2.0`, Package & Publish to LAN
- **Files:**
  - Modify: `release.json`, `scripts/package_app.py`, `installer/SSBOM_Manager.iss`
- **Steps:**
  1. Verify `config/settings.json` is 100% clean (`validate_clean_settings_template`).
  2. Ensure `KNOWN_ISCC_PATHS` in `scripts/package_app.py` includes local Inno Setup `ISCC.exe` if needed.
  3. Bump version to `1.2.0` across `release.json`, `scripts/package_app.py`, and `installer/SSBOM_Manager.iss`, with clear Vietnamese release notes.
  4. Execute `python scripts/package_app.py --build-update --compile-installer --publish-dir "\\fstvn01\Data\00_KDTVN Common(KDTVN共通)\⑤Production Engineering(製造技術)\Hang muc can luu\Vinh\Pm_sosanhBOM\release_update" --setup-dir "\\fstvn01\Data\00_KDTVN Common(KDTVN共通)\⑤Production Engineering(製造技術)\Hang muc can luu\Vinh\Pm_sosanhBOM"`.
  5. Verify `--health-check`, SHA-256 digests, `latest.json`, setup `.exe` on LAN, and zero `.part` files.
