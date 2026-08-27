from __future__ import annotations

import datetime as dt
from dataclasses import dataclass, field
from pathlib import Path


@dataclass(frozen=True)
class StrategyDefinition:
    """“策略信息.xlsx”中的一项策略配置。"""

    name: str
    advisory_fee: float
    history_path: Path


@dataclass(frozen=True)
class Holding:
    """单次调仓记录中的一只基金；权重统一用小数表示。"""

    code: str
    name: str
    asset_class: str
    secondary_market: str
    pre_weight: float
    post_weight: float


@dataclass
class StrategySnapshot:
    """某策略最新一期的持仓及汇总指标。"""

    name: str
    effective_date: dt.date
    holdings: list[Holding]
    turnover: float
    stock_exposure: float | None = None
    convertible_exposure: float | None = None
    source_file: str = ""
    valuation_date: dt.date | None = None

    @property
    def active_holdings(self) -> list[Holding]:
        return [holding for holding in self.holdings if holding.post_weight > 1e-12]


@dataclass
class RiskMonitorRow:
    """“收益与风险监控”工作表的一行。"""

    strategy_name: str
    refresh_date: dt.date
    strategy_category: str | None = None
    inception_date: dt.date | None = None
    current_equity_position: float | None = None
    equity_position_range: str | None = None
    return_target: str | None = None
    drawdown_line_1: float | None = None
    drawdown_line_2: float | None = None
    weekly_return: float | None = None
    cumulative_return: float | None = None
    annualized_return: float | None = None
    max_drawdown: float | None = None
    turnover: float | None = None
    advisory_fee: float | None = None
    unmet_advisory_fee: float | None = None
    manager: str | None = None
    investment_scope: str | None = None
    risk_level: str | None = None
    source_note: str = ""
    extra: dict[str, object] = field(default_factory=dict)
