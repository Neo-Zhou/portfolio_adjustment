from __future__ import annotations

import datetime as dt
import math
import statistics
from collections import defaultdict
from dataclasses import dataclass
from pathlib import Path

import openpyxl

from .loaders import load_history_blocks, to_date
from .market_data import RAW_CACHE_SHEET


FEE_DAY_COUNT = 365


@dataclass(frozen=True)
class PerformanceResult:
    start_date: dt.date
    end_date: dt.date
    latest_nav: float
    weekly_return: float
    cumulative_return: float
    annualized_return: float
    annualized_volatility: float
    max_drawdown: float
    fund_names: dict[str, str]
    current_weights: dict[str, float]
    daily_rows: tuple[dict[str, object], ...]


def _date_range(start: dt.date, end: dt.date):
    current = start
    while current <= end:
        yield current
        current += dt.timedelta(days=1)


def _read_strategy_cache(
    path: Path,
) -> tuple[
    dict[str, dict[dt.date, float]],
    dict[str, dict[dt.date, float]],
    dict[str, str],
]:
    """读取统一策略缓存，拆分普通基金复权净值和货币基金每万份收益。"""

    import csv

    fund_values: dict[str, dict[dt.date, float]] = defaultdict(dict)
    money_values: dict[str, dict[dt.date, float]] = defaultdict(dict)
    names: dict[str, str] = {}
    if path.suffix.lower() == ".csv":
        with path.open("r", encoding="utf-8-sig", newline="") as handle:
            rows = list(csv.DictReader(handle))
    else:
        workbook = openpyxl.load_workbook(path, read_only=True, data_only=True)
        sheet = workbook[RAW_CACHE_SHEET]
        iterator = sheet.iter_rows(values_only=True)
        headers = next(iterator, ())
        rows = [dict(zip(headers, values)) for values in iterator]
        workbook.close()

    for row in rows:
        ticker = str(row["ticker"]).split(".", 1)[0].zfill(6)
        values = money_values if row["dataType"] == "daily_profit" else fund_values
        values[ticker][to_date(row["endDate"])] = float(row["value"])
        names[ticker] = str(row["secShortName"] or "")
    return dict(fund_values), dict(money_values), names


def _run_strategy(
    dates: list[dt.date],
    tickers: list[str],
    market: dict[str, dict[dt.date, float]],
    weights: dict[dt.date, dict[str, float]],
    annual_fee: float,
) -> list[dict[str, object]]:
    start = dates[0]
    positions = {ticker: weights[start].get(ticker, 0.0) for ticker in tickers}
    nav = 1.0
    peak = 1.0
    rows: list[dict[str, object]] = [
        {
            "date": start,
            "rebalance": True,
            "gross_return": 0.0,
            "fee_amount": 0.0,
            "daily_return": 0.0,
            "nav": nav,
            "cumulative_return": 0.0,
            "drawdown": 0.0,
            "weights": positions.copy(),
        }
    ]

    for index in range(1, len(dates)):
        current = dates[index]
        previous = dates[index - 1]
        previous_nav = nav
        gross_positions = {
            ticker: positions[ticker] * market[ticker][current] / market[ticker][previous]
            for ticker in tickers
        }
        gross_total = sum(gross_positions.values())
        gross_return = gross_total / previous_nav - 1
        # 投顾费与收益年化均采用自然年 365 天口径。
        fee_amount = gross_total * annual_fee / FEE_DAY_COUNT
        nav = gross_total - fee_amount
        if current in weights:
            positions = {ticker: nav * weights[current].get(ticker, 0.0) for ticker in tickers}
        else:
            scale = nav / gross_total
            positions = {ticker: value * scale for ticker, value in gross_positions.items()}
        peak = max(peak, nav)
        rows.append(
            {
                "date": current,
                "rebalance": current in weights,
                "gross_return": gross_return,
                "fee_amount": fee_amount,
                "daily_return": nav / previous_nav - 1,
                "nav": nav,
                "cumulative_return": nav - 1,
                "drawdown": nav / peak - 1,
                # 投顾费按组合资产等比例扣除，不改变各基金相对仓位。
                "weights": {
                    ticker: value / nav if nav else 0.0
                    for ticker, value in positions.items()
                },
            }
        )
    return rows


def calculate_performance(
    history_path: Path,
    cache_path: Path,
    annual_fee: float,
) -> PerformanceResult:
    """依据调仓后权重和策略缓存，按自然日复算扣费后的组合收益。"""

    blocks = load_history_blocks(history_path)
    weights = {date: {holding.code: holding.post_weight for holding in holdings} for date, holdings in blocks.items()}
    tickers = sorted({holding.code for holdings in blocks.values() for holding in holdings})
    money_tickers = {
        holding.code
        for holdings in blocks.values()
        for holding in holdings
        if "货币" in holding.secondary_market or "现金" in holding.asset_class
    }
    fund_nav, money_profit, fund_names = _read_strategy_cache(cache_path)

    # 结束日只由最新持仓决定；已卖出的旧基金不应让组合净值停在其最后披露日。
    current_weight_date = max(weights)
    current_tickers = {
        ticker for ticker, weight in weights[current_weight_date].items() if weight > 1e-12
    }
    latest_dates: list[dt.date] = []
    for ticker in current_tickers:
        series = money_profit.get(ticker) if ticker in money_tickers else fund_nav.get(ticker)
        if not series:
            raise ValueError(f"策略缓存缺少当前持仓基金 {ticker} 的数据：{cache_path}")
        latest_dates.append(max(series))

    start = min(weights)
    end = min(latest_dates)
    if end < start:
        raise ValueError(f"策略缓存的最新日期 {end} 早于策略起始日 {start}：{cache_path}")
    dates = list(_date_range(start, end))
    market: dict[str, dict[dt.date, float]] = {ticker: {} for ticker in tickers}
    for ticker in tickers:
        if ticker in money_tickers:
            index_value = 1.0
            for date in dates:
                if date != start:
                    index_value *= 1 + money_profit[ticker].get(date, 0.0) / 10000
                market[ticker][date] = index_value
            continue
        prior_values = [(date, value) for date, value in fund_nav[ticker].items() if date <= start]
        last_value: float | None = max(prior_values)[1] if prior_values else None
        if weights[start].get(ticker, 0.0) > 1e-12 and last_value is None:
            raise ValueError(f"基金 {ticker} 在策略起始日之前没有可用净值：{cache_path}")
        for date in dates:
            if date in fund_nav[ticker]:
                last_value = fund_nav[ticker][date]
            market[ticker][date] = last_value if last_value is not None else 1.0

    rows = _run_strategy(dates, tickers, market, weights, annual_fee)
    elapsed_days = (end - start).days
    latest_nav = float(rows[-1]["nav"])
    daily_returns = [float(row["daily_return"]) for row in rows[1:]]
    base_date = end - dt.timedelta(days=7)
    base_row = next((row for row in rows if row["date"] == base_date), rows[max(0, len(rows) - 8)])
    return PerformanceResult(
        start_date=start,
        end_date=end,
        latest_nav=latest_nav,
        weekly_return=latest_nav / float(base_row["nav"]) - 1,
        cumulative_return=latest_nav - 1,
        annualized_return=latest_nav ** (365 / elapsed_days) - 1 if elapsed_days else 0.0,
        annualized_volatility=statistics.pstdev(daily_returns) * math.sqrt(365) if daily_returns else 0.0,
        max_drawdown=min(float(row["drawdown"]) for row in rows),
        fund_names=fund_names,
        current_weights={
            str(ticker): float(weight)
            for ticker, weight in dict(rows[-1]["weights"]).items()
        },
        daily_rows=tuple(rows),
    )
