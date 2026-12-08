"""Feature F8: Cross-Station Total Aggregation Isolation Tests.

Verifies:
1. Components used across multiple stations/sub-units (e.g. standard screws) are summed correctly.
2. Cross-station sum matching R3 total yields 'OK'.
3. Cross-station sum differing from R3 total yields 'NG'.
4. Single-station parts pass through correctly.
5. Floating-point quantities (e.g. grease, wire lengths) aggregate with decimal precision.
"""

from __future__ import annotations

import pandas as pd
import pytest

from src.core.reconciliation import (
    ReconciliationEngine,
    aggregate_cross_station,
    aggregate_cross_station_totals,
)


class TestF08CrossStation:
    """Test suite for Feature F8: Cross-Station Total Aggregation."""

    def test_f08_sum_shared_screws_across_units(self) -> None:
        """Test 1: Sum shared screw quantities used across multiple stations."""
        cttt = pd.DataFrame([
            {"MÃ LINH KIỆN": "B1303060", "SUB": "LSU", "SỐ LƯỢNG": 4.0},
            {"MÃ LINH KIỆN": "B1303060", "SUB": "FUSER", "SỐ LƯỢNG": 6.0},
            {"MÃ LINH KIỆN": "B1303060", "SUB": "FRAME", "SỐ LƯỢNG": 10.0},
        ])
        r3 = pd.DataFrame([
            {"part_code": "B1303060", "r3_total_qty": 20.0},
        ])

        totals = aggregate_cross_station_totals(cttt, r3)
        assert len(totals) == 1
        assert totals.iloc[0]["CTTT_SUM_QTY"] == 20.0
        assert totals.iloc[0]["STATUS"] == "OK"

    def test_f08_cross_station_matching_yields_ok(self) -> None:
        """Test 2: When CTTT aggregated total equals R3 grand total, status is 'OK'."""
        cttt = pd.DataFrame([
            {"MÃ LINH KIỆN": "PART1", "SỐ LƯỢNG": 2.0},
            {"MÃ LINH KIỆN": "PART1", "SỐ LƯỢNG": 3.0},
        ])
        r3 = pd.DataFrame([
            {"part_code": "PART1", "r3_total_qty": 5.0},
        ])

        engine = ReconciliationEngine()
        totals = engine.aggregate_cross_station(cttt, r3)
        assert totals.iloc[0]["STATUS"] == "OK"

    def test_f08_cross_station_mismatch_yields_ng(self) -> None:
        """Test 3: When CTTT sum does not equal R3 grand total, status is 'NG'."""
        cttt = pd.DataFrame([
            {"MÃ LINH KIỆN": "PART1", "SỐ LƯỢNG": 2.0},
            {"MÃ LINH KIỆN": "PART1", "SỐ LƯỢNG": 2.0},
        ])
        r3 = pd.DataFrame([
            {"part_code": "PART1", "r3_total_qty": 5.0},
        ])

        totals = aggregate_cross_station(cttt, r3)
        assert totals.iloc[0]["CTTT_SUM_QTY"] == 4.0
        assert totals.iloc[0]["r3_total_qty"] == 5.0
        assert totals.iloc[0]["STATUS"] == "NG"

    def test_f08_single_station_components_preserved(self) -> None:
        """Test 4: Components used in only a single sub-unit aggregate without distortion."""
        cttt = pd.DataFrame([
            {"MÃ LINH KIỆN": "UNIQUE_LENS", "SỐ LƯỢNG": 1.0},
        ])
        r3 = pd.DataFrame([
            {"part_code": "UNIQUE_LENS", "r3_total_qty": 1.0},
        ])

        totals = aggregate_cross_station_totals(cttt, r3)
        assert totals.iloc[0]["CTTT_SUM_QTY"] == 1.0
        assert totals.iloc[0]["STATUS"] == "OK"

    def test_f08_roundtrip_precision_floating_quantities(self) -> None:
        """Test 5: Accurate summation of fractional quantities."""
        cttt = pd.DataFrame([
            {"MÃ LINH KIỆN": "GREASE", "SỐ LƯỢNG": 0.25},
            {"MÃ LINH KIỆN": "GREASE", "SỐ LƯỢNG": 0.75},
        ])
        r3 = pd.DataFrame([
            {"part_code": "GREASE", "r3_total_qty": 1.0},
        ])

        totals = aggregate_cross_station(cttt, r3)
        assert totals.iloc[0]["CTTT_SUM_QTY"] == 1.0
        assert totals.iloc[0]["STATUS"] == "OK"

    def test_f08_three_way_plm_sumif_and_or_discrepancy_logic(self) -> None:
        """Test 6: Reconcile cross-station CTTT totals against BOTH R3 and active PLM totals."""
        cttt = pd.DataFrame([
            # Part A: CTTT=5 (2+3), R3=5, PLM=5 (2+3) -> BOTH OK -> Check='OK'
            {"MÃ LINH KIỆN": "302YJ00001", "SUB": "LSU", "SỐ LƯỢNG": 2.0, "TÊN LINH KIỆN": "SCREW A", "PHỤ TRÁCH": "Hai"},
            {"MÃ LINH KIỆN": "302YJ00001", "SUB": "FUSER", "SỐ LƯỢNG": 3.0, "TÊN LINH KIỆN": "SCREW A", "PHỤ TRÁCH": "Son"},
            # Part B: CTTT=4, R3=4 (OK), PLM=2 (NG) -> Check='NG'
            {"MÃ LINH KIỆN": "302YJ00002", "SUB": "LSU", "SỐ LƯỢNG": 4.0, "TÊN LINH KIỆN": "BRACKET B", "PHỤ TRÁCH": "Hai"},
            # Part C: CTTT=4, R3=3 (NG), PLM=4 (OK) -> Check='NG'
            {"MÃ LINH KIỆN": "302YJ00003", "SUB": "FRAME", "SỐ LƯỢNG": 4.0, "TÊN LINH KIỆN": "GEAR C", "PHỤ TRÁCH": "Duy"},
            # Part D: CTTT=2, R3=2 (OK), Missing in PLM (#N/A) -> Check='NG'
            {"MÃ LINH KIỆN": "302YJ00004", "SUB": "ISU", "SỐ LƯỢNG": 2.0, "TÊN LINH KIỆN": "CLIP D", "PHỤ TRÁCH": "Nam"},
        ])
        r3 = pd.DataFrame([
            {"part_code": "302YJ00001", "r3_total_qty": 5.0},
            {"part_code": "302YJ00002", "r3_total_qty": 4.0},
            {"part_code": "302YJ00003", "r3_total_qty": 3.0},
            {"part_code": "302YJ00004", "r3_total_qty": 2.0},
        ])
        plm = pd.DataFrame([
            {"item_id": "302YJ00001", "quantity": 2.0, "revision": "A"},
            {"item_id": "302YJ00001", "quantity": 3.0, "revision": "A"},
            {"item_id": "302YJ00002", "quantity": 1.0, "revision": "A"},
            {"item_id": "302YJ00002", "quantity": 1.0, "revision": "A"},
            {"item_id": "302YJ00003", "quantity": 4.0, "revision": "A"},
        ])

        totals = aggregate_cross_station(cttt, r3, plm_totals=plm).set_index("MÃ LINH KIỆN")

        assert totals.loc["302YJ00001", "plm_total_qty"] == 5.0
        assert totals.loc["302YJ00001", "comp_r3_total"] == "OK"
        assert totals.loc["302YJ00001", "comp_plm_total"] == "OK"
        assert totals.loc["302YJ00001", "Check"] == "OK"
        assert totals.loc["302YJ00001", "STATUS"] == "OK"

        assert totals.loc["302YJ00002", "plm_total_qty"] == 2.0
        assert totals.loc["302YJ00002", "comp_r3_total"] == "OK"
        assert totals.loc["302YJ00002", "comp_plm_total"] == "NG"
        assert totals.loc["302YJ00002", "Check"] == "NG"
        assert totals.loc["302YJ00002", "STATUS"] == "NG"

        assert totals.loc["302YJ00003", "comp_r3_total"] == "NG"
        assert totals.loc["302YJ00003", "comp_plm_total"] == "OK"
        assert totals.loc["302YJ00003", "Check"] == "NG"

        assert totals.loc["302YJ00004", "comp_r3_total"] == "OK"
        assert totals.loc["302YJ00004", "comp_plm_total"] == "#N/A"
        assert totals.loc["302YJ00004", "Check"] == "NG"
