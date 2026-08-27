from __future__ import annotations

import datetime as dt
from pathlib import Path
from typing import Any

import openpyxl

from .models import Holding, StrategyDefinition, StrategySnapshot


TRAILING_TURNOVER_DAYS = 365


def to_date(value: Any) -> dt.date:
    """兼容 Excel 日期、datetime 和 ISO 日期字符串。"""

    if isinstance(value, dt.datetime):
        return value.date()
    if isinstance(value, dt.date):
        return value
    return dt.date.fromisoformat(str(value).strip()[:10])


def normalize_code(value: Any) -> str:
    """将基金代码统一为 6 位文本，避免 Excel 丢失前导零。"""

    if isinstance(value, (int, float)):
        return str(int(value)).zfill(6)
    return str(value).strip().split(".")[0].zfill(6)


def as_float(value: Any, default: float = 0.0) -> float:
    if isinstance(value, (int, float)):
        return float(value)
    if value in (None, "", "-"):
        return default
    try:
        return float(str(value).replace("%", "").strip())
    except ValueError:
        return default


def load_history_blocks(path: Path) -> dict[dt.date, list[Holding]]:
    """读取组合调仓历史；日期占一行，随后是该期基金明细。"""

    workbook = openpyxl.load_workbook(path, data_only=True)
    sheet = workbook.worksheets[0]
    headers = [cell.value for cell in sheet[1]]
    blocks: dict[dt.date, list[Holding]] = {}
    current_date: dt.date | None = None
    for values in sheet.iter_rows(min_row=2, values_only=True):
        if values[0] is not None and all(value is None for value in values[1:]):
            current_date = to_date(values[0])
            blocks[current_date] = []
            continue
        if current_date is None or len(values) < 9 or values[3] is None:
            continue
        row = dict(zip(headers, values))
        blocks[current_date].append(
            Holding(
                code=normalize_code(row["产品代码"]),
                name=str(row["产品名称"] or "").strip(),
                asset_class=str(row["资产大类"] or "").strip(),
                secondary_market=str(row["二级市场"] or "").strip(),
                pre_weight=as_float(row["调仓前配比(%)"]) / 100,
                post_weight=as_float(row["调仓后配比(%)"]) / 100,
            )
        )
    workbook.close()
    if not blocks:
        raise ValueError(f"未在调仓历史中识别到有效数据：{path}")
    return blocks


def load_latest_snapshot(strategy_name: str, path: Path) -> StrategySnapshot:
    blocks = load_history_blocks(path)
    latest_date = max(blocks)
    holdings = blocks[latest_date]
    turnover = calculate_trailing_year_turnover(blocks, latest_date)
    return StrategySnapshot(strategy_name, latest_date, holdings, turnover, source_file=str(path))


def calculate_trailing_year_turnover(
    blocks: dict[dt.date, list[Holding]],
    as_of: dt.date,
) -> float:
    """汇总截止日向前365天内每次调仓的单边换手率。"""

    cutoff = as_of - dt.timedelta(days=TRAILING_TURNOVER_DAYS)
    return sum(
        sum(abs(item.post_weight - item.pre_weight) for item in holdings) / 2
        for effective_date, holdings in blocks.items()
        if cutoff <= effective_date <= as_of
    )


def load_strategy_definitions(history_dir: Path) -> list[StrategyDefinition]:
    """按“策略信息.xlsx”的行顺序发现策略及同名调仓历史文件。"""

    path = history_dir / "策略信息.xlsx"
    workbook = openpyxl.load_workbook(path, data_only=True)
    sheet = workbook.worksheets[0]
    result: list[StrategyDefinition] = []
    seen_names: set[str] = set()
    for name, fee, *_ in sheet.iter_rows(min_row=2, values_only=True):
        if name:
            strategy_name = str(name).strip()
            if strategy_name in seen_names:
                workbook.close()
                raise ValueError(f"策略信息中存在重复策略：{strategy_name}")
            seen_names.add(strategy_name)
            if fee in (None, "", "-"):
                workbook.close()
                raise ValueError(f"策略信息中“{strategy_name}”缺少投顾费率。")
            advisory_fee = as_float(fee)
            if isinstance(fee, str) and "%" in fee:
                advisory_fee /= 100
            if not 0 <= advisory_fee < 1:
                workbook.close()
                raise ValueError(f"策略“{strategy_name}”投顾费率不合理：{fee!r}")
            history_path = history_dir / f"{strategy_name}.xlsx"
            if not history_path.is_file():
                workbook.close()
                raise FileNotFoundError(
                    f"策略信息中存在“{strategy_name}”，但目录中缺少同名调仓文件：{history_path}"
                )
            result.append(
                StrategyDefinition(
                    name=strategy_name,
                    advisory_fee=advisory_fee,
                    history_path=history_path,
                )
            )
    workbook.close()
    if not result:
        raise ValueError(f"策略信息表中没有有效策略：{path}")
    return result


def shorten_fund_name(name: str) -> str:
    """当净值缓存没有简称时，对历史文件中的全称做保守缩写。"""

    replacements = [
        ("型证券投资基金", ""), ("证券投资基金", ""), ("市场基金", ""), ("发起式", ""),
        ("A类", "A"), ("B类", "B"), ("C类", "C"), ("D类", "D"), ("E类", "E"), ("I类", "I"),
    ]
    result = name.strip()
    for old, new in replacements:
        result = result.replace(old, new)
    return result
