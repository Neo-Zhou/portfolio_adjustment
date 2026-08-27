from __future__ import annotations

import datetime as dt
import tempfile
import unittest
from pathlib import Path

import openpyxl

from portfolio_tracking.loaders import (
    calculate_trailing_year_turnover,
    load_strategy_definitions,
    shorten_fund_name,
)
from portfolio_tracking.market_data import strategy_cache_key
from portfolio_tracking.models import Holding, RiskMonitorRow, StrategySnapshot
from portfolio_tracking.performance import _run_strategy
from portfolio_tracking.workbook import build_workbook


class LoaderTests(unittest.TestCase):
    def test_shorten_fund_name(self) -> None:
        self.assertEqual(
            shorten_fund_name("中信保诚至泰中短债债券型证券投资基金C类"),
            "中信保诚至泰中短债债券C",
        )

    def test_strategy_cache_key_keeps_original_name(self) -> None:
        self.assertEqual(strategy_cache_key("鑫期添"), "鑫期添")
        self.assertEqual(strategy_cache_key("常青树固收加1号"), "常青树固收加1号")

    def test_strategy_cache_key_rejects_invalid_filename_character(self) -> None:
        with self.assertRaises(ValueError):
            strategy_cache_key("策略/一号")

    def test_strategy_definitions_follow_information_sheet(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            workbook = openpyxl.Workbook()
            sheet = workbook.active
            sheet.append(["策略组合名称", "投顾费率"])
            sheet.append(["策略甲", 0.003])
            sheet.append(["策略乙", 0.006])
            workbook.save(root / "策略信息.xlsx")
            workbook.close()
            for name in ("策略甲", "策略乙"):
                history = openpyxl.Workbook()
                history.save(root / f"{name}.xlsx")
                history.close()

            definitions = load_strategy_definitions(root)
            self.assertEqual([item.name for item in definitions], ["策略甲", "策略乙"])
            self.assertEqual([item.advisory_fee for item in definitions], [0.003, 0.006])

    def test_template_expands_for_three_strategies(self) -> None:
        project_root = Path(__file__).resolve().parents[1]
        template = project_root / "files/file_template/tracking_template.xlsx"
        holding = Holding("000001", "示例基金", "固定收益", "纯债", 1.0, 1.0)
        snapshots = [
            StrategySnapshot(f"策略{index}", dt.date(2026, 8, 20), [holding], 0.0)
            for index in range(1, 4)
        ]
        risks = [
            RiskMonitorRow(f"策略{index}", dt.date(2026, 8, 20))
            for index in range(1, 4)
        ]
        with tempfile.TemporaryDirectory() as directory:
            output = Path(directory) / "dynamic.xlsx"
            build_workbook(template, output, snapshots, risks, {"000001": "示例基金"})
            workbook = openpyxl.load_workbook(output, data_only=False)
            sheet = workbook["调仓情况"]
            self.assertEqual(sheet.max_column, 8)
            self.assertEqual(sheet["G1"].value, "策略3\n（最新仓位占比）")
            self.assertEqual(sheet["H1"].value, "策略3\n（预计调仓仓位）")
            self.assertEqual(workbook["收益与风险监控"].max_row, 4)
            workbook.close()

    def test_advisory_fee_uses_365_day_basis(self) -> None:
        start = dt.date(2026, 8, 19)
        end = start + dt.timedelta(days=1)
        rows = _run_strategy(
            dates=[start, end],
            tickers=["000001"],
            market={"000001": {start: 1.0, end: 1.0}},
            weights={start: {"000001": 1.0}},
            annual_fee=0.365,
        )
        self.assertAlmostEqual(rows[0]["nav"], 1.0, places=12)
        self.assertAlmostEqual(rows[-1]["nav"], 0.999, places=12)

    def test_current_weights_include_nav_drift_after_rebalance(self) -> None:
        start = dt.date(2026, 8, 19)
        end = start + dt.timedelta(days=1)
        rows = _run_strategy(
            dates=[start, end],
            tickers=["000001", "000002"],
            market={
                "000001": {start: 1.0, end: 2.0},
                "000002": {start: 1.0, end: 1.0},
            },
            weights={start: {"000001": 0.5, "000002": 0.5}},
            annual_fee=0.0,
        )

        current = rows[-1]["weights"]
        self.assertAlmostEqual(current["000001"], 2 / 3)
        self.assertAlmostEqual(current["000002"], 1 / 3)

    def test_trailing_year_turnover_sums_rebalances_in_window(self) -> None:
        as_of = dt.date(2026, 8, 20)
        holding_10_percent = Holding("000001", "基金甲", "固收", "纯债", 0.4, 0.6)
        holding_20_percent = Holding("000002", "基金乙", "固收", "纯债", 0.7, 0.3)
        blocks = {
            as_of - dt.timedelta(days=366): [holding_20_percent],  # 窗口外，不计入。
            as_of - dt.timedelta(days=365): [holding_10_percent],  # 起始边界，计入10%。
            as_of: [holding_20_percent],  # 截止日，计入20%。
        }

        self.assertAlmostEqual(calculate_trailing_year_turnover(blocks, as_of), 0.30)


if __name__ == "__main__":
    unittest.main()
