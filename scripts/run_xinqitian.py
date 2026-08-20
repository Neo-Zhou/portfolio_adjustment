from __future__ import annotations

import csv
import datetime as dt
import json
import math
import statistics
from collections import defaultdict
from pathlib import Path

from inspect_xlsx import read_workbook


ROOT = Path(__file__).resolve().parents[1]
HOLDINGS_FILE = ROOT / "files" / "file_his_comb" / "鑫期添.xlsx"
FUND_NAV_FILE = ROOT / ".tmp" / "uqer" / "fund_nav.csv"
MONEY_NAV_FILE = ROOT / ".tmp" / "uqer" / "money_nav.csv"
OUT_DIR = ROOT / ".tmp" / "xinqitian"
ANNUAL_FEE = 0.003


def parse_date(value: str) -> dt.date:
    return dt.date.fromisoformat(value[:10])


def date_range(start: dt.date, end: dt.date):
    day = start
    while day <= end:
        yield day
        day += dt.timedelta(days=1)


def load_holdings():
    workbook = read_workbook(HOLDINGS_FILE)
    rows = next(iter(workbook.values()))
    header = rows[0]
    current_date = None
    records = []
    for row in rows[1:]:
        if row and isinstance(row[0], str) and len(row) == 1:
            current_date = parse_date(row[0])
            continue
        if not row or current_date is None or len(row) < 9:
            continue
        rec = dict(zip(header, row + [None] * (len(header) - len(row))))
        rec["生效日期"] = current_date
        rec["产品代码"] = str(rec["产品代码"]).zfill(6)
        records.append(rec)

    weights = defaultdict(dict)
    pre_weights = defaultdict(dict)
    names = {}
    for rec in records:
        d = rec["生效日期"]
        ticker = rec["产品代码"]
        weights[d][ticker] = float(rec["调仓后配比(%)"] or 0) / 100
        pre_weights[d][ticker] = float(rec["调仓前配比(%)"] or 0) / 100
        names[ticker] = rec["产品名称"]
    return records, dict(weights), dict(pre_weights), names


def read_fund_nav():
    values = defaultdict(dict)
    names = {}
    with FUND_NAV_FILE.open("r", encoding="gb18030", newline="") as f:
        for row in csv.DictReader(f):
            ticker = row["ticker"].zfill(6)
            d = parse_date(row["endDate"])
            values[ticker][d] = float(row["ADJUST_NAV"])
            names[ticker] = row["secShortName"]
    return dict(values), names


def read_money_profit():
    profits = {}
    name = ""
    with MONEY_NAV_FILE.open("r", encoding="gb18030", newline="") as f:
        for row in csv.DictReader(f):
            profits[parse_date(row["endDate"])] = float(row["dailyProfit"])
            name = row["secShortName"]
    return profits, name


def max_common_date(tickers, fund_nav, money_profit):
    latest = []
    for ticker in tickers:
        latest.append(max(money_profit) if ticker == "000905" else max(fund_nav[ticker]))
    return min(latest)


def aligned_market(tickers, start, end, fund_nav, money_profit):
    dates = list(date_range(start, end))
    market = {ticker: {} for ticker in tickers}
    raw = {ticker: {} for ticker in tickers}

    money_index = 1.0
    for d in dates:
        if d == start:
            money_index = 1.0
        else:
            profit = money_profit.get(d, 0.0)
            money_index *= 1 + profit / 10000
        market["000905"][d] = money_index
        raw["000905"][d] = money_profit.get(d)

    for ticker in tickers:
        if ticker == "000905":
            continue
        last = None
        for d in dates:
            if d in fund_nav[ticker]:
                last = fund_nav[ticker][d]
                raw[ticker][d] = last
            else:
                raw[ticker][d] = None
            market[ticker][d] = 1.0 if last is None else last
    return dates, market, raw


def run_strategy(dates, tickers, market, weights, annual_fee):
    positions = {}
    rows = []
    start = dates[0]
    for ticker in tickers:
        positions[ticker] = weights[start].get(ticker, 0.0)
    nav = 1.0
    peak = 1.0
    total_fees = 0.0
    gross_positions = positions.copy()

    rows.append({
        "date": start,
        "rebalance": True,
        "gross_return": 0.0,
        "fee_amount": 0.0,
        "daily_return": 0.0,
        "nav": 1.0,
        "cumulative_return": 0.0,
        "drawdown": 0.0,
        "gross_positions": gross_positions.copy(),
        "end_positions": positions.copy(),
    })

    for idx in range(1, len(dates)):
        d = dates[idx]
        prev_d = dates[idx - 1]
        prev_nav = nav
        gross_positions = {
            ticker: positions[ticker] * market[ticker][d] / market[ticker][prev_d]
            for ticker in tickers
        }
        gross_total = sum(gross_positions.values())
        gross_return = gross_total / prev_nav - 1
        fee_amount = gross_total * annual_fee / 365
        nav = gross_total - fee_amount
        total_fees += fee_amount
        if d in weights:
            positions = {ticker: nav * weights[d].get(ticker, 0.0) for ticker in tickers}
        else:
            scale = nav / gross_total
            positions = {ticker: value * scale for ticker, value in gross_positions.items()}
        peak = max(peak, nav)
        rows.append({
            "date": d,
            "rebalance": d in weights,
            "gross_return": gross_return,
            "fee_amount": fee_amount,
            "daily_return": nav / prev_nav - 1,
            "nav": nav,
            "cumulative_return": nav - 1,
            "drawdown": nav / peak - 1,
            "gross_positions": gross_positions.copy(),
            "end_positions": positions.copy(),
        })
    return rows, total_fees


def pre_weight_checks(rows, tickers, material_pre, weights):
    by_date = {row["date"]: row for row in rows}
    checks = []
    for d in sorted(weights):
        if d == rows[0]["date"]:
            continue
        gross = by_date[d]["gross_positions"]
        total = sum(gross.values())
        for ticker in tickers:
            model = gross[ticker] / total if total else 0.0
            material = material_pre.get(d, {}).get(ticker, 0.0)
            checks.append({
                "date": d,
                "ticker": ticker,
                "model_pre_weight": model,
                "material_pre_weight": material,
                "difference": model - material,
            })
    return checks


def write_csv(path, rows, fieldnames):
    with path.open("w", encoding="utf-8-sig", newline="") as f:
        writer = csv.DictWriter(f, fieldnames=fieldnames)
        writer.writeheader()
        writer.writerows(rows)


def main():
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    records, weights, material_pre, holding_names = load_holdings()
    fund_nav, api_names = read_fund_nav()
    money_profit, money_name = read_money_profit()
    tickers = sorted({r["产品代码"] for r in records})
    start = min(weights)
    end = max_common_date(tickers, fund_nav, money_profit)
    dates, market, raw = aligned_market(tickers, start, end, fund_nav, money_profit)
    result, total_fees = run_strategy(dates, tickers, market, weights, ANNUAL_FEE)
    gross_result, _ = run_strategy(dates, tickers, market, weights, 0.0)
    checks = pre_weight_checks(result, tickers, material_pre, weights)

    holding_rows = []
    for rec in sorted(records, key=lambda x: (x["生效日期"], x["产品代码"])):
        holding_rows.append({
            "生效日期": rec["生效日期"].isoformat(),
            "资产大类": rec["资产大类"],
            "二级市场": rec["二级市场"],
            "产品代码": rec["产品代码"],
            "产品名称": rec["产品名称"],
            "调整类型": rec["调整类型"],
            "初始配比": float(rec["初始配比(%)"] or 0) / 100,
            "调仓前配比": float(rec["调仓前配比(%)"] or 0) / 100,
            "调仓后配比": float(rec["调仓后配比(%)"] or 0) / 100,
        })
    write_csv(OUT_DIR / "holding_records.csv", holding_rows, list(holding_rows[0]))

    weight_rows = []
    for d in sorted(weights):
        row = {"date": d.isoformat()}
        row.update({ticker: weights[d].get(ticker, 0.0) for ticker in tickers})
        weight_rows.append(row)
    write_csv(OUT_DIR / "weights_wide.csv", weight_rows, ["date"] + tickers)

    market_rows = []
    for d in dates:
        row = {"date": d.isoformat()}
        for ticker in tickers:
            row[f"raw_{ticker}"] = raw[ticker][d]
            row[f"index_{ticker}"] = market[ticker][d]
        market_rows.append(row)
    write_csv(
        OUT_DIR / "daily_market.csv",
        market_rows,
        ["date"] + [item for ticker in tickers for item in (f"raw_{ticker}", f"index_{ticker}")],
    )

    result_rows = []
    for item in result:
        row = {
            "date": item["date"].isoformat(),
            "rebalance": int(item["rebalance"]),
            "gross_return": item["gross_return"],
            "fee_amount": item["fee_amount"],
            "daily_return": item["daily_return"],
            "nav": item["nav"],
            "cumulative_return": item["cumulative_return"],
            "drawdown": item["drawdown"],
        }
        for ticker in tickers:
            row[f"gross_{ticker}"] = item["gross_positions"][ticker]
            row[f"end_{ticker}"] = item["end_positions"][ticker]
        result_rows.append(row)
    result_fields = [
        "date", "rebalance", "gross_return", "fee_amount", "daily_return", "nav",
        "cumulative_return", "drawdown",
    ] + [item for ticker in tickers for item in (f"gross_{ticker}", f"end_{ticker}")]
    write_csv(OUT_DIR / "strategy_result.csv", result_rows, result_fields)

    check_rows = []
    for item in checks:
        check_rows.append({
            "date": item["date"].isoformat(),
            "ticker": item["ticker"],
            "model_pre_weight": item["model_pre_weight"],
            "material_pre_weight": item["material_pre_weight"],
            "difference": item["difference"],
        })
    write_csv(OUT_DIR / "pre_weight_checks.csv", check_rows, list(check_rows[0]))

    daily_returns = [r["daily_return"] for r in result[1:]]
    elapsed_days = (end - start).days
    annualized_return = result[-1]["nav"] ** (365 / elapsed_days) - 1 if elapsed_days else 0.0
    annualized_volatility = statistics.pstdev(daily_returns) * math.sqrt(365) if daily_returns else 0.0
    summary = {
        "strategy": "鑫期添",
        "start_date": start.isoformat(),
        "end_date": end.isoformat(),
        "calendar_days": elapsed_days,
        "latest_nav": result[-1]["nav"],
        "cumulative_return": result[-1]["cumulative_return"],
        "gross_latest_nav_before_advisory_fee": gross_result[-1]["nav"],
        "gross_cumulative_return_before_advisory_fee": gross_result[-1]["cumulative_return"],
        "fee_drag_on_nav": gross_result[-1]["nav"] - result[-1]["nav"],
        "annualized_return": annualized_return,
        "annualized_volatility": annualized_volatility,
        "max_drawdown": min(r["drawdown"] for r in result),
        "total_fee_amount_nav_units": total_fees,
        "annual_advisory_fee": ANNUAL_FEE,
        "rebalance_dates": [d.isoformat() for d in sorted(weights)],
        "tickers": tickers,
        "api_names": {**api_names, "000905": money_name},
        "max_abs_pre_weight_difference": max(abs(c["difference"]) for c in checks),
        "weight_sum_checks": {d.isoformat(): sum(w.values()) for d, w in sorted(weights.items())},
    }
    (OUT_DIR / "summary.json").write_text(json.dumps(summary, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps(summary, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
