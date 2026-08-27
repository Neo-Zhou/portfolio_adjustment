from __future__ import annotations

import datetime as dt
from dataclasses import replace
from pathlib import Path

from . import __version__
from .loaders import (
    calculate_trailing_year_turnover,
    load_history_blocks,
    load_latest_snapshot,
    load_strategy_definitions,
)
from .market_data import (
    MONEY_SOURCE,
    FUND_SOURCE,
    StrategyCacheManager,
    strategy_cache_key,
    write_strategy_nav_sheet,
)
from .models import RiskMonitorRow, StrategyDefinition, StrategySnapshot
from .performance import PerformanceResult, calculate_performance
from .qa import recalculate_render_verify
from .workbook import build_workbook


ROOT = Path(__file__).resolve().parents[1]
VERSION = __version__
TEMPLATE = ROOT / "files" / "file_template" / "tracking_template.xlsx"
HISTORY_DIR = ROOT / "files" / "file_his_comb"
CACHE_DIR = ROOT / ".tmp" / "strategy_cache"
UQER_CONFIG = ROOT / "config" / "init.ini"
DEFAULT_OUTPUT = ROOT / "outputs" / f"策略组合跟踪表_{dt.date.today():%Y%m%d}_v{VERSION}.xlsx"


def _require_files(paths: list[Path]) -> None:
    missing = [str(path) for path in paths if not path.is_file()]
    if missing:
        joined = "\n- ".join(missing)
        raise FileNotFoundError(f"缺少运行所需的当前数据文件：\n- {joined}")


def _infer_known_exposures(snapshot: StrategySnapshot) -> None:
    """仅对现金/纯债/短债组合确认零股票和零转债，其余策略不做穿透推测。"""

    no_equity_markets = ("货币", "纯债", "短债", "中短债")
    markets = [holding.secondary_market for holding in snapshot.active_holdings]
    if markets and all(any(keyword in market for keyword in no_equity_markets) for market in markets):
        snapshot.stock_exposure = 0.0
        snapshot.convertible_exposure = 0.0


def _build_risk_row(
    definition: StrategyDefinition,
    snapshot: StrategySnapshot,
    performance: PerformanceResult,
    cache_name: str,
) -> RiskMonitorRow:
    current_equity = None
    if snapshot.stock_exposure is not None and snapshot.convertible_exposure is not None:
        current_equity = snapshot.stock_exposure + snapshot.convertible_exposure

    return RiskMonitorRow(
        strategy_name=definition.name,
        refresh_date=performance.end_date,
        inception_date=performance.start_date,
        current_equity_position=current_equity,
        weekly_return=performance.weekly_return,
        cumulative_return=performance.cumulative_return,
        annualized_return=performance.annualized_return,
        max_drawdown=performance.max_drawdown,
        turnover=snapshot.turnover,
        advisory_fee=definition.advisory_fee,
        source_note=(
            f"调仓：{definition.history_path.name}；费率：策略信息.xlsx；"
            f"净值缓存：{cache_name}。普通基金：{FUND_SOURCE}；货币基金：{MONEY_SOURCE}。"
            "最新仓位按最近调仓后各基金净值涨跌漂移并重新归一化；"
            "换手率为数据刷新日前365天内各次单边换手率之和；"
            "投顾费按年费率÷365逐自然日扣除。模板中无法从现存来源计算的字段保持空白。"
        ),
    )


def run_pipeline(output_path: Path = DEFAULT_OUTPUT, render: bool = True) -> dict[str, object]:
    """自动发现全部策略、更新缓存、复算收益并填充用户模板。"""

    output_path = output_path.resolve()
    _require_files([TEMPLATE, HISTORY_DIR / "策略信息.xlsx", UQER_CONFIG])
    definitions = load_strategy_definitions(HISTORY_DIR)
    cache_keys = [strategy_cache_key(definition.name) for definition in definitions]
    if len(set(cache_keys)) != len(cache_keys):
        raise ValueError("策略组合名称重复，无法生成唯一缓存文件名。")
    cache_manager = StrategyCacheManager(CACHE_DIR, UQER_CONFIG)

    snapshots: list[StrategySnapshot] = []
    risk_rows: list[RiskMonitorRow] = []
    short_names: dict[str, str] = {}
    cache_updates: dict[str, dict[str, object]] = {}

    for definition in definitions:
        blocks = load_history_blocks(definition.history_path)
        snapshot = load_latest_snapshot(definition.name, definition.history_path)
        cache = cache_manager.update(definition.name, blocks)
        performance = calculate_performance(
            definition.history_path,
            cache.path,
            definition.advisory_fee,
        )
        # 最新仓位不是调仓目标权重的原样复制，而是按调仓后的复权净值涨跌漂移到刷新日。
        snapshot.holdings = [
            replace(
                holding,
                post_weight=performance.current_weights.get(holding.code, 0.0),
            )
            for holding in snapshot.holdings
        ]
        snapshot.valuation_date = performance.end_date
        _infer_known_exposures(snapshot)
        # “近一年”统一以该策略可用净值的数据刷新日为截止日。
        snapshot.turnover = calculate_trailing_year_turnover(blocks, performance.end_date)
        write_strategy_nav_sheet(
            cache.path,
            definition.name,
            performance.daily_rows,
            performance.fund_names,
        )

        total_weight = sum(item.post_weight for item in snapshot.active_holdings)
        if abs(total_weight - 1) > 1e-6:
            raise ValueError(f"{snapshot.name} 最新仓位合计不是 100%：{total_weight:.8%}")

        snapshots.append(snapshot)
        risk_rows.append(_build_risk_row(definition, snapshot, performance, cache.path.name))
        short_names.update(performance.fund_names)
        cache_updates[definition.name] = {
            "path": str(cache.path),
            "rows": cache.row_count,
            "downloaded_rows": cache.downloaded_rows,
            "performance_date": performance.end_date.isoformat(),
        }

    build_workbook(TEMPLATE, output_path, snapshots, risk_rows, short_names)
    qa: dict[str, object] = {"formula_errors": [], "previews": [], "sheet_sizes": {}}
    if render:
        qa = recalculate_render_verify(output_path, ROOT / ".tmp" / "tracking_preview")
        if qa["formula_errors"]:
            raise ValueError(f"输出工作簿存在公式错误：{qa['formula_errors']}")

    return {
        "version": VERSION,
        "output": str(output_path),
        "strategies": [definition.name for definition in definitions],
        "fund_count": len({item.code for snapshot in snapshots for item in snapshot.active_holdings}),
        "cache_updates": cache_updates,
        "formula_errors": qa["formula_errors"],
        "sheet_sizes": qa["sheet_sizes"],
        "previews": qa["previews"],
    }
