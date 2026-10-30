"""Tests for interactive column resizing and smart auto-fit across all 14 application tables."""

from __future__ import annotations

import os
from pathlib import Path

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

import pytest
from PyQt6.QtCore import QCoreApplication
from PyQt6.QtWidgets import (
    QApplication,
    QComboBox,
    QHeaderView,
    QTableWidget,
    QTableWidgetItem,
    QTreeWidget,
    QTreeWidgetItem,
)

from src.gui.styles.table_utils import (
    TableColumnResizer,
    auto_fit_table_columns,
    compute_optimal_column_width,
    setup_interactive_table,
)


def _assert_all_columns_interactive(view: QTableWidget | QTreeWidget) -> None:
    header = view.horizontalHeader() if isinstance(view, QTableWidget) else view.header()
    assert header is not None
    assert header.stretchLastSection() is False
    for col in range(view.columnCount()):
        assert header.sectionResizeMode(col) == QHeaderView.ResizeMode.Interactive, (
            f"Column {col} of {view} is not Interactive: {header.sectionResizeMode(col)}"
        )


def test_table_column_resizer_interactive_and_double_click(qapp):
    """Verify QTableWidget columns are Interactive, auto-fit to content/widgets, and handle double-click."""
    table = QTableWidget(2, 3)
    table.setHorizontalHeaderLabels(["STT", "Phụ trách công đoạn", "Tên máy"])
    table.setItem(0, 0, QTableWidgetItem("1"))
    table.setItem(0, 1, QTableWidgetItem("Nguyễn Văn A - Kỹ sư phụ trách chính công đoạn Fuser & Image"))

    combo = QComboBox()
    combo.setEditable(True)
    combo.addItems(["(Không áp dụng)", "bra235ppm_long_model_name"])
    combo.setCurrentText("bra235ppm_long_model_name")
    if combo.lineEdit() is not None:
        combo.lineEdit().setCursorPosition(len("bra235ppm_long_model_name"))
    table.setCellWidget(0, 2, combo)

    resizer = setup_interactive_table(
        table,
        default_widths={0: 48, 1: 120, 2: 115},
        min_widths={0: 42, 1: 90, 2: 100},
        stretch_cols=[1],
    )
    assert isinstance(resizer, TableColumnResizer)
    _assert_all_columns_interactive(table)

    # Editable QComboBox cursor must be reset to 0 so left characters are not clipped
    if combo.lineEdit() is not None:
        assert combo.lineEdit().cursorPosition() == 0

    # Long text in col 1 and combo in col 2 should expand beyond initial narrow defaults
    assert table.columnWidth(1) > 180
    assert table.columnWidth(2) >= 140

    # Simulate user dragging column 1 narrower, then double-clicking header handle to auto-fit
    table.setColumnWidth(1, 95)
    assert table.columnWidth(1) == 95
    table.horizontalHeader().sectionHandleDoubleClicked.emit(1)
    QCoreApplication.processEvents()
    assert table.columnWidth(1) > 180


def test_tree_column_resizer_interactive_and_auto_fit(qapp):
    """Verify QTreeWidget columns are Interactive and auto-fit hierarchical items."""
    tree = QTreeWidget()
    tree.setColumnCount(3)
    tree.setHeaderLabels(["Tên linh kiện / Cụm", "Cấp", "Mã linh kiện"])

    root = QTreeWidgetItem(["MAIN FRAME ASSEMBLY UNIT", "L1", "302ND01010"])
    child = QTreeWidgetItem(["SUB BRACKET HOLDER LONG DESCRIPTION PART", "L2", "302ND99999"])
    root.addChild(child)
    tree.addTopLevelItem(root)
    root.setExpanded(True)

    setup_interactive_table(
        tree,
        default_widths={0: 160, 1: 60, 2: 100},
        stretch_cols=[0],
    )
    _assert_all_columns_interactive(tree)
    assert tree.columnWidth(0) >= 180


def test_all_14_application_tables_have_interactive_resizing(qapp, tmp_path: Path):
    """Audit all 14 tables/trees across the GUI modules to ensure 100% Interactive resize mode."""
    from src.gui.bom_filter_dialog import BOMFilterConfigDialog
    from src.gui.bom_visual_builder_dialog import BOMVisualRuleBuilderDialog
    from src.gui.leader_view import (
        LeaderSessionState,
        ModelMachineManagerDialog,
        Step1ProjectSetupWidget,
        Step2DataSourcingWidget,
        Step3TrackingConsolidationWidget,
    )
    from src.gui.member_roster_dialog import MemberRosterDialog
    from src.gui.member_view import MemberWorkspaceView
    from src.gui.pcd_plan_dialog import PCDPlanScanDialog
    from src.gui.plm_download_dialog import BOMScanDialog, PLMDownloadDialog
    from src.gui.standalone_bom_filter_dialog import StandaloneBOMFilterDialog
    from src.reporting.outlook_mailer import OutlookMailer
    from src.services.machine_dict_service import MachineDictService

    state = LeaderSessionState(base_dir=tmp_path)
    dict_svc = MachineDictService()
    mailer = OutlookMailer()

    # 1. ModelMachineManagerDialog.table_emails
    dlg_model = ModelMachineManagerDialog(dict_service=dict_svc)
    _assert_all_columns_interactive(dlg_model.table_emails)

    # 2 & 3. Step1ProjectSetupWidget.machine_table & staff_table (Table 1.2 & Table 1.3)
    step1 = Step1ProjectSetupWidget(state=state, mailer=mailer)
    _assert_all_columns_interactive(step1.machine_table)
    _assert_all_columns_interactive(step1.staff_table)
    # Specifically verify Table 1.3 (from user screenshot): Phòng Ban (col 2) & Tên máy (col 3)
    assert step1.staff_table.columnWidth(2) >= 80
    assert step1.staff_table.columnWidth(3) >= 120
    if step1.staff_table.rowCount() > 0:
        w_combo = step1.staff_table.cellWidget(0, 3)
        if isinstance(w_combo, QComboBox) and w_combo.lineEdit() is not None:
            assert w_combo.lineEdit().cursorPosition() == 0

    # 4. Step2DataSourcingWidget.sourcing_table
    step2 = Step2DataSourcingWidget(state=state)
    _assert_all_columns_interactive(step2.sourcing_table)

    # 5. Step3TrackingConsolidationWidget.submission_table
    step3 = Step3TrackingConsolidationWidget(state=state)
    _assert_all_columns_interactive(step3.submission_table)

    # 6, 7, 8. MemberWorkspaceView.cttt_table, msi_table, label_table
    member_view = MemberWorkspaceView(base_dir=tmp_path)
    _assert_all_columns_interactive(member_view.cttt_table)
    _assert_all_columns_interactive(member_view.msi_table)
    _assert_all_columns_interactive(member_view.label_table)

    # 9. MemberRosterDialog.member_table
    dlg_roster = MemberRosterDialog(base_dir=tmp_path)
    _assert_all_columns_interactive(dlg_roster.member_table)

    # 10. BOMFilterConfigDialog.rules_table
    dlg_filter = BOMFilterConfigDialog()
    _assert_all_columns_interactive(dlg_filter.rules_table)

    # 11. BOMVisualRuleBuilderDialog.tree_widget
    dlg_visual = BOMVisualRuleBuilderDialog()
    _assert_all_columns_interactive(dlg_visual.tree_widget)

    # 12. PCDPlanScanDialog.table
    dlg_pcd = PCDPlanScanDialog(mailer=mailer)
    _assert_all_columns_interactive(dlg_pcd.table)

    # 13a & 13b. BOMScanDialog.table & PLMDownloadDialog.date_table
    dlg_scan = BOMScanDialog(dest_dir=tmp_path)
    _assert_all_columns_interactive(dlg_scan.table)

    dlg_plm = PLMDownloadDialog(default_dir=tmp_path)
    _assert_all_columns_interactive(dlg_plm.date_table)

    # 14. StandaloneBOMFilterDialog.table_files
    dlg_standalone = StandaloneBOMFilterDialog(initial_path=tmp_path)
    _assert_all_columns_interactive(dlg_standalone.table_files)

    for w in (
        dlg_model,
        step1,
        step2,
        step3,
        member_view,
        dlg_roster,
        dlg_filter,
        dlg_visual,
        dlg_pcd,
        dlg_scan,
        dlg_plm,
        dlg_standalone,
    ):
        w.close()
