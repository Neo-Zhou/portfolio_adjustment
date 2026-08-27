from __future__ import annotations

import csv
import datetime as dt
import math
import re
from configparser import ConfigParser
from dataclasses import dataclass
from pathlib import Path
from typing import Iterable, Mapping

import openpyxl
import uqer
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Font, PatternFill
from uqer import DataAPI

from .models import Holding


CACHE_COLUMNS = (
    "strategy",
    "ticker",
    "secShortName",
    "endDate",
    "dataType",
    "value",
    "source",
)
FUND_SOURCE = "https://api.wmcloud.com/data/v1/api/fund/getFundNav.csv"
MONEY_SOURCE = "https://api.wmcloud.com/data/v1/api/fund/getFundDivm.csv"
RAW_CACHE_SHEET = "行情缓存"
STRATEGY_NAV_SHEET = "策略后复权净值"
INVALID_FILENAME_CHARACTERS = re.compile(r'[<>:"/\\|?*\x00-\x1f]')
WINDOWS_RESERVED_NAMES = {
    "CON", "PRN", "AUX", "NUL",
    *(f"COM{index}" for index in range(1, 10)),
    *(f"LPT{index}" for index in range(1, 10)),
}


@dataclass(frozen=True)
class CacheUpdateResult:
    """单个策略缓存更新完成后的审计信息。"""

    strategy_name: str
    cache_key: str
    path: Path
    row_count: int
    downloaded_rows: int
    cache_date: dt.date


def strategy_cache_key(strategy_name: str) -> str:
    """验证策略组合名称可直接、安全地用作 Windows 缓存文件名。"""

    name = strategy_name.strip()
    if not name or name != strategy_name:
        raise ValueError(f"策略组合名称为空或首尾含空格：{strategy_name!r}")
    if INVALID_FILENAME_CHARACTERS.search(name) or name.endswith((".", " ")):
        raise ValueError(f"策略组合名称包含 Windows 文件名禁用字符：{strategy_name!r}")
    if name.split(".", 1)[0].upper() in WINDOWS_RESERVED_NAMES:
        raise ValueError(f"策略组合名称是 Windows 保留文件名：{strategy_name!r}")
    return name


def _load_token(config_path: Path) -> str:
    config = ConfigParser()
    if not config.read(config_path, encoding="utf-8"):
        raise FileNotFoundError(f"无法读取优矿配置：{config_path}")
    token = config.get("uqer", "token", fallback="").strip()
    if not token:
        raise ValueError(f"配置文件缺少 uqer.token：{config_path}")
    return token


def _is_money_holding(holding: Holding) -> bool:
    return "货币" in holding.secondary_market or "现金" in holding.asset_class


def _cache_strategy(path: Path) -> str | None:
    """从缓存内容识别所属策略，因此旧拼音文件也能自动迁移。"""

    if path.suffix.lower() == ".csv":
        with path.open("r", encoding="utf-8-sig", newline="") as handle:
            row = next(csv.DictReader(handle), None)
    else:
        workbook = openpyxl.load_workbook(path, read_only=True, data_only=True)
        sheet = workbook[RAW_CACHE_SHEET] if RAW_CACHE_SHEET in workbook.sheetnames else workbook.worksheets[0]
        rows = sheet.iter_rows(values_only=True)
        headers = next(rows, ())
        values = next(rows, None)
        row = dict(zip(headers, values)) if values else None
        workbook.close()
    return str(row.get("strategy") or "").strip() if row else None


def _strategy_cache_paths(cache_dir: Path, strategy_name: str) -> list[Path]:
    candidates: list[tuple[str, int, Path]] = []
    for path in cache_dir.iterdir():
        # Excel打开工作簿时会生成“~$”锁文件，不属于有效缓存。
        if not path.is_file() or path.name.startswith("~$"):
            continue
        match = re.search(r"_huancun_(\d{8})\.(csv|xlsx)$", path.name, re.IGNORECASE)
        if match and _cache_strategy(path) == strategy_name:
            # 同一天同时存在旧CSV和新XLSX时优先读取XLSX。
            candidates.append((match.group(1), int(path.suffix.lower() == ".xlsx"), path))
    return [path for _, _, path in sorted(candidates)]


def _latest_cache(cache_dir: Path, strategy_name: str) -> Path | None:
    candidates = _strategy_cache_paths(cache_dir, strategy_name)
    return candidates[-1] if candidates else None


def _read_cache(path: Path | None) -> dict[tuple[str, str, str], dict[str, str]]:
    if path is None:
        return {}
    records: dict[tuple[str, str, str], dict[str, str]] = {}
    if path.suffix.lower() == ".csv":
        with path.open("r", encoding="utf-8-sig", newline="") as handle:
            rows = list(csv.DictReader(handle))
    else:
        workbook = openpyxl.load_workbook(path, read_only=True, data_only=True)
        sheet = workbook[RAW_CACHE_SHEET] if RAW_CACHE_SHEET in workbook.sheetnames else workbook.worksheets[0]
        iterator = sheet.iter_rows(values_only=True)
        headers = next(iterator, ())
        rows = [dict(zip(headers, values)) for values in iterator]
        workbook.close()

    for raw_row in rows:
        end_date = raw_row["endDate"]
        if isinstance(end_date, (dt.date, dt.datetime)):
            end_date = end_date.strftime("%Y-%m-%d")
        row = {
            column: "" if raw_row.get(column) is None else str(raw_row.get(column))
            for column in CACHE_COLUMNS
        }
        row["ticker"] = row["ticker"].split(".", 1)[0].zfill(6)
        row["endDate"] = str(end_date)[:10]
        key = (row["ticker"], row["endDate"], row["dataType"])
        records[key] = row
    return records


def _style_header(sheet, last_column: int) -> None:
    fill = PatternFill("solid", fgColor="FF1F4E78")
    for cell in sheet[1][:last_column]:
        cell.fill = fill
        cell.font = Font(name="微软雅黑", size=10, bold=True, color="FFFFFFFF")
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    sheet.row_dimensions[1].height = 30
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = f"A1:{openpyxl.utils.get_column_letter(last_column)}{sheet.max_row}"
    sheet.sheet_view.showGridLines = False


def _write_raw_cache_workbook(
    path: Path,
    records: Mapping[tuple[str, str, str], Mapping[str, str]],
) -> None:
    """将统一行情缓存写入XLSX首个工作表。"""

    workbook = openpyxl.Workbook()
    sheet = workbook.active
    sheet.title = RAW_CACHE_SHEET
    sheet.append(list(CACHE_COLUMNS))
    for key in sorted(records):
        row = records[key]
        sheet.append(
            [
                row["strategy"],
                row["ticker"],
                row["secShortName"],
                dt.date.fromisoformat(row["endDate"]),
                row["dataType"],
                float(row["value"]),
                row["source"],
            ]
        )
    _style_header(sheet, len(CACHE_COLUMNS))
    sheet.column_dimensions["A"].width = 22
    sheet.column_dimensions["B"].width = 12
    sheet.column_dimensions["C"].width = 28
    sheet.column_dimensions["D"].width = 13
    sheet.column_dimensions["E"].width = 15
    sheet.column_dimensions["F"].width = 14
    sheet.column_dimensions["G"].width = 65
    for cell in sheet["D"][1:]:
        cell.number_format = "yyyy-mm-dd"
    path.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(path)
    workbook.close()


def write_strategy_nav_sheet(
    cache_path: Path,
    strategy_name: str,
    daily_rows: Iterable[Mapping[str, object]],
    fund_names: Mapping[str, str],
) -> None:
    """在策略缓存中写入成立以来的逐日组合复权净值和期末漂移仓位。"""

    rows = list(daily_rows)
    if not rows or abs(float(rows[0]["nav"]) - 1.0) > 1e-12:
        raise ValueError(f"{strategy_name} 的成立日后复权净值必须为1.0。")
    tickers = sorted(
        {str(ticker) for row in rows for ticker in dict(row.get("weights") or {}).keys()},
        key=int,
    )
    workbook = openpyxl.load_workbook(cache_path)
    if STRATEGY_NAV_SHEET in workbook.sheetnames:
        existing = workbook[STRATEGY_NAV_SHEET]
        expected_columns = 8 + len(tickers)
        data_matches = existing.max_row == len(rows) + 1 and existing.max_column == expected_columns
        if data_matches:
            for row_number, row in enumerate(rows, start=2):
                existing_date = existing.cell(row_number, 1).value
                if isinstance(existing_date, dt.datetime):
                    existing_date = existing_date.date()
                if existing_date != row["date"] or abs(
                    float(existing.cell(row_number, 6).value) - float(row["nav"])
                ) > 1e-12:
                    data_matches = False
                    break
                weights = dict(row.get("weights") or {})
                if any(
                    abs(float(existing.cell(row_number, column).value or 0.0) - float(weights.get(ticker, 0.0)))
                    > 1e-12
                    for column, ticker in enumerate(tickers, start=9)
                ):
                    data_matches = False
                    break
        if data_matches:
            # 内容完全一致时不覆盖文件，允许用户同时只读查看当日缓存。
            workbook.close()
            return
        del workbook[STRATEGY_NAV_SHEET]
    sheet = workbook.create_sheet(STRATEGY_NAV_SHEET)
    headers = [
        "日期", "是否调仓", "日毛收益率", "当日投顾费（净值单位）", "日净收益率",
        "策略后复权净值（成立日=1）", "累计收益率", "回撤",
        *[f"{ticker} {fund_names.get(ticker, '')}\n期末仓位" for ticker in tickers],
    ]
    sheet.append(headers)
    for row in rows:
        weights = dict(row.get("weights") or {})
        sheet.append(
            [
                row["date"],
                "是" if row["rebalance"] else "否",
                row["gross_return"],
                row["fee_amount"],
                row["daily_return"],
                row["nav"],
                row["cumulative_return"],
                row["drawdown"],
                *[weights.get(ticker, 0.0) for ticker in tickers],
            ]
        )
    _style_header(sheet, len(headers))
    sheet["F1"].comment = Comment(
        f"{strategy_name}以成立日净值1.0为基准；普通基金使用后复权单位净值，"
        "货币基金使用每万份收益；投顾费按年费率÷365逐自然日扣除。",
        "User",
    )
    sheet.column_dimensions["A"].width = 13
    sheet.column_dimensions["B"].width = 10
    for column in ("C", "D", "E", "F", "G", "H"):
        sheet.column_dimensions[column].width = 18
    for column in range(9, len(headers) + 1):
        sheet.column_dimensions[openpyxl.utils.get_column_letter(column)].width = 24
    for cell in sheet["A"][1:]:
        cell.number_format = "yyyy-mm-dd"
    for row_number in range(2, sheet.max_row + 1):
        for column in (3, 5, 7, 8, *range(9, len(headers) + 1)):
            sheet.cell(row_number, column).number_format = "0.0000%"
        sheet.cell(row_number, 4).number_format = "0.00000000"
        sheet.cell(row_number, 6).number_format = "0.000000"
    workbook.save(cache_path)
    workbook.close()


def _next_begin_date(
    records: dict[tuple[str, str, str], dict[str, str]],
    tickers: set[str],
    data_type: str,
    default: dt.date,
) -> dt.date:
    """按每只基金的缓存覆盖计算批量增量下载起点；新增基金会回溯完整历史。"""

    next_dates: list[dt.date] = []
    for ticker in tickers:
        dates = [
            dt.date.fromisoformat(end_date)
            for (record_ticker, end_date, record_type) in records
            if record_ticker == ticker and record_type == data_type
        ]
        next_dates.append(max(dates) + dt.timedelta(days=1) if dates else default)
    return min(next_dates, default=default)


def _download_records(
    strategy_name: str,
    tickers: set[str],
    data_type: str,
    begin_date: dt.date,
    end_date: dt.date,
) -> list[dict[str, str]]:
    if not tickers or begin_date > end_date:
        return []

    ticker_list = sorted(tickers)
    if data_type == "daily_profit":
        frame = DataAPI.FundDivmGet(
            ticker=ticker_list,
            beginDate=begin_date,
            endDate=end_date,
            field=["ticker", "secShortName", "endDate", "dailyProfit"],
            pandas="1",
        )
        value_column = "dailyProfit"
        source = MONEY_SOURCE
    else:
        frame = DataAPI.FundNavGet(
            ticker=ticker_list,
            beginDate=begin_date,
            endDate=end_date,
            field=["ticker", "secShortName", "endDate", "ADJUST_NAV"],
            pandas="1",
        )
        value_column = "ADJUST_NAV"
        source = FUND_SOURCE

    records: list[dict[str, str]] = []
    for row in frame.to_dict(orient="records"):
        value = row.get(value_column)
        if value is None:
            continue
        numeric_value = float(value)
        if math.isnan(numeric_value):
            continue
        records.append(
            {
                "strategy": strategy_name,
                "ticker": str(row["ticker"]).zfill(6),
                "secShortName": str(row.get("secShortName") or "").strip(),
                "endDate": str(row["endDate"])[:10],
                "dataType": data_type,
                "value": str(numeric_value),
                "source": source,
            }
        )
    return records


class StrategyCacheManager:
    """为策略增量下载优矿数据，并以策略组合原名维护日期缓存。"""

    def __init__(self, cache_dir: Path, config_path: Path, run_date: dt.date | None = None):
        self.cache_dir = cache_dir.resolve()
        self.cache_dir.mkdir(parents=True, exist_ok=True)
        self.run_date = run_date or dt.date.today()
        uqer.Client(token=_load_token(config_path))

    def update(self, strategy_name: str, blocks: dict[dt.date, list[Holding]]) -> CacheUpdateResult:
        cache_key = strategy_cache_key(strategy_name)
        prior_path = _latest_cache(self.cache_dir, strategy_name)
        records = _read_cache(prior_path)

        holdings = [holding for period in blocks.values() for holding in period]
        money_tickers = {holding.code for holding in holdings if _is_money_holding(holding)}
        fund_tickers = {holding.code for holding in holdings} - money_tickers
        history_buffer = min(blocks) - dt.timedelta(days=14)

        fund_begin = _next_begin_date(records, fund_tickers, "adjust_nav", history_buffer)
        money_begin = _next_begin_date(records, money_tickers, "daily_profit", history_buffer)
        downloaded = [
            *_download_records(
                strategy_name, fund_tickers, "adjust_nav", fund_begin, self.run_date
            ),
            *_download_records(
                strategy_name, money_tickers, "daily_profit", money_begin, self.run_date
            ),
        ]
        for row in downloaded:
            records[(row["ticker"], row["endDate"], row["dataType"])] = row

        missing = sorted(
            ticker
            for ticker in fund_tickers | money_tickers
            if not any(key[0] == ticker for key in records)
        )
        if missing:
            raise ValueError(f"{strategy_name} 下载后仍缺少基金数据：{missing}")

        target = self.cache_dir / f"{cache_key}_huancun_{self.run_date:%Y%m%d}.xlsx"
        temporary = target.with_name(f"{target.stem}.tmp.xlsx")
        if prior_path is not None and prior_path == target and not downloaded:
            # 当日XLSX已是最新且没有增量行情时直接复用，避免覆盖用户正在查看的文件。
            temporary.unlink(missing_ok=True)
        else:
            _write_raw_cache_workbook(temporary, records)
            temporary.replace(target)

        # 新缓存落盘成功后，只清理同一策略的旧日期缓存，避免目录长期堆积。
        for old_path in _strategy_cache_paths(self.cache_dir, strategy_name):
            if old_path != target and old_path.resolve().parent == self.cache_dir:
                old_path.unlink()

        return CacheUpdateResult(
            strategy_name=strategy_name,
            cache_key=cache_key,
            path=target,
            row_count=len(records),
            downloaded_rows=len(downloaded),
            cache_date=self.run_date,
        )
