from __future__ import annotations

from copy import copy
from pathlib import Path

import openpyxl
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, Side
from openpyxl.utils import get_column_letter

from .loaders import shorten_fund_name
from .models import RiskMonitorRow, StrategySnapshot


PERCENT_FORMAT = "0.00%"


def _copy_cell_style(source, target) -> None:
    target.font = copy(source.font)
    target.fill = copy(source.fill)
    target.border = copy(source.border)
    target.alignment = copy(source.alignment)
    target.number_format = source.number_format
    target.protection = copy(source.protection)


def _find_label_row(sheet, label: str) -> int:
    for row in range(1, sheet.max_row + 1):
        value = sheet.cell(row, 1).value
        if isinstance(value, str) and value.startswith(label):
            return row
    raise ValueError(f"模板工作表 {sheet.title} 未找到标签：{label}")


def _find_first_label_row(sheet, labels: tuple[str, ...]) -> int:
    """兼容模板标题在版本迭代中的文字调整。"""

    for label in labels:
        try:
            return _find_label_row(sheet, label)
        except ValueError:
            continue
    raise ValueError(f"模板工作表 {sheet.title} 未找到任一标签：{labels}")


def _configure_strategy_columns(sheet, snapshots: list[StrategySnapshot]) -> dict[str, int]:
    """按策略数量动态扩展“当前仓位/预计调仓”列对，并复制模板样式。"""

    if not snapshots:
        raise ValueError("至少需要一个策略才能生成调仓情况表。")

    target_last_column = 2 + 2 * len(snapshots)
    if sheet.max_column < target_last_column:
        sheet.insert_cols(sheet.max_column + 1, target_last_column - sheet.max_column)
    elif sheet.max_column > target_last_column:
        sheet.delete_cols(target_last_column + 1, sheet.max_column - target_last_column)

    current_columns: dict[str, int] = {}
    for index, snapshot in enumerate(snapshots):
        current_column = 3 + index * 2
        expected_column = current_column + 1
        current_columns[snapshot.name] = current_column
        for row in range(1, sheet.max_row + 1):
            _copy_cell_style(sheet.cell(row, 3), sheet.cell(row, current_column))
            _copy_cell_style(sheet.cell(row, 4), sheet.cell(row, expected_column))
            sheet.cell(row, current_column).value = None
            sheet.cell(row, expected_column).value = None
        sheet.cell(1, current_column).value = f"{snapshot.name}\n（最新仓位占比）"
        sheet.cell(1, expected_column).value = f"{snapshot.name}\n（预计调仓仓位）"
        if snapshot.valuation_date is not None:
            sheet.cell(1, current_column).comment = Comment(
                f"以{snapshot.effective_date:%Y-%m-%d}最新调仓目标权重为起点，"
                f"按各基金后复权净值漂移至{snapshot.valuation_date:%Y-%m-%d}后重新归一化。",
                "User",
            )
        for column in (current_column, expected_column):
            sheet.column_dimensions[get_column_letter(column)].width = 18
    return current_columns


def _populate_holdings_sheet(sheet, snapshots: list[StrategySnapshot], short_names: dict[str, str]) -> None:
    current_columns = _configure_strategy_columns(sheet, snapshots)
    last_strategy_column = 2 + 2 * len(snapshots)
    summary_start = _find_label_row(sheet, "仓位合计")
    available_rows = summary_start - 2
    union_codes = sorted(
        {holding.code for snapshot in snapshots for holding in snapshot.active_holdings},
        key=int,
    )
    if len(union_codes) > available_rows:
        sheet.insert_rows(summary_start, amount=len(union_codes) - available_rows)

    last_data_row = 1 + len(union_codes)
    source_style_row = 2
    for row in range(2, last_data_row + 1):
        for col in range(1, last_strategy_column + 1):
            _copy_cell_style(sheet.cell(source_style_row, col), sheet.cell(row, col))
            sheet.cell(row, col).value = None
        sheet.row_dimensions[row].height = sheet.row_dimensions[source_style_row].height

    holdings_by_strategy = {
        snapshot.name: {holding.code: holding for holding in snapshot.active_holdings}
        for snapshot in snapshots
    }
    all_names = {holding.code: holding.name for snapshot in snapshots for holding in snapshot.active_holdings}
    for index, code in enumerate(union_codes, start=2):
        sheet.cell(index, 1).value = code
        sheet.cell(index, 1).number_format = "@"
        sheet.cell(index, 2).value = short_names.get(code) or shorten_fund_name(all_names[code])
        for snapshot in snapshots:
            column = current_columns[snapshot.name]
            holding = holdings_by_strategy[snapshot.name].get(code)
            sheet.cell(index, column).value = holding.post_weight if holding else None
            sheet.cell(index, column).number_format = PERCENT_FORMAT

    summary_row = _find_label_row(sheet, "仓位合计")
    turnover_row = _find_first_label_row(
        sheet,
        ("当前近一年换手率", "近一年换手率", "当前换手率"),
    )
    sheet.cell(turnover_row, 1).value = "近一年换手率"
    stock_row = _find_label_row(sheet, "策略组合股票持仓")
    convertible_row = _find_label_row(sheet, "策略组合转债持仓")
    total_row = _find_label_row(sheet, "合计")
    for snapshot in snapshots:
        col = current_columns[snapshot.name]
        letter = get_column_letter(col)
        sheet.cell(summary_row, col).value = f"=SUM({letter}2:{letter}{last_data_row})"
        sheet.cell(turnover_row, col).value = snapshot.turnover
        sheet.cell(stock_row, col).value = snapshot.stock_exposure
        sheet.cell(convertible_row, col).value = snapshot.convertible_exposure
        # 两项穿透数据必须同时有来源才计算合计，避免空白被 Excel 显示成 0%。
        sheet.cell(total_row, col).value = (
            f"={letter}{stock_row}+{letter}{convertible_row}"
            if snapshot.stock_exposure is not None and snapshot.convertible_exposure is not None
            else None
        )
        for row in (summary_row, turnover_row, stock_row, convertible_row, total_row):
            sheet.cell(row, col).number_format = PERCENT_FORMAT
        sheet.cell(turnover_row, col).comment = Comment(
            f"来源：{snapshot.source_file}\n"
            "口径：数据刷新日前365天内，各次0.5×Σ|调仓后权重-调仓前权重|之和",
            "User",
        )

    sheet.freeze_panes = "A2"
    sheet.column_dimensions["A"].width = max(sheet.column_dimensions["A"].width or 0, 18)
    sheet.column_dimensions["B"].width = max(sheet.column_dimensions["B"].width or 0, 34)
    for col in range(3, last_strategy_column + 1):
        letter = get_column_letter(col)
        sheet.column_dimensions[letter].width = max(sheet.column_dimensions[letter].width or 0, 18)
    last_letter = get_column_letter(last_strategy_column)
    sheet.auto_filter.ref = f"A1:{last_letter}{last_data_row}"
    sheet.print_area = f"A1:{last_letter}{total_row}"
    sheet.page_setup.orientation = "landscape"
    sheet.page_setup.fitToWidth = 1
    sheet.sheet_properties.pageSetUpPr.fitToPage = True


def _populate_risk_sheet(sheet, rows: list[RiskMonitorRow]) -> None:
    headers = [sheet.cell(1, col).value for col in range(1, 20)]
    expected = [
        "策略名称", "数据刷新日期", "策略类别", "成立时间", "权益仓位（目前）", "权益仓位范围",
        "收益目标预期", "一档最大回撤控制线", "二档最大回撤控制线", "上周收益率", "累计收益率",
        "年化收益率", "最大回撤", "换手率", "投顾服务费", "投顾服务费（未达标）", "策略经理",
        "投资范围", "风险等级",
    ]
    if headers != expected:
        raise ValueError("收益与风险监控模板标题与预期不一致，已停止写入。")

    # 模板可能保留旧数据行；每次都由当前策略信息表完整重建。
    if sheet.max_row > 1:
        sheet.delete_rows(2, sheet.max_row - 1)

    thin = Side(style="thin", color="FF7F7F7F")
    body_border = Border(left=thin, right=thin, top=thin, bottom=thin)
    font_name = sheet.cell(1, 1).font.name or "宋体"
    for row_number, item in enumerate(rows, start=2):
        values = [
            item.strategy_name, item.refresh_date, item.strategy_category, item.inception_date,
            item.current_equity_position, item.equity_position_range, item.return_target,
            item.drawdown_line_1, item.drawdown_line_2, item.weekly_return, item.cumulative_return,
            item.annualized_return, item.max_drawdown, item.turnover, item.advisory_fee,
            item.unmet_advisory_fee, item.manager, item.investment_scope, item.risk_level,
        ]
        for col, value in enumerate(values, start=1):
            cell = sheet.cell(row_number, col)
            cell.value = value
            cell.font = Font(name=font_name, size=10.5, color="FF000000")
            cell.border = body_border
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        sheet.cell(row_number, 18).alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        sheet.cell(row_number, 1).comment = Comment(item.source_note, "User") if item.source_note else None
        for col in (5, 8, 9, 10, 11, 12, 13, 14, 15, 16):
            sheet.cell(row_number, col).number_format = PERCENT_FORMAT
        for col in (2, 4):
            sheet.cell(row_number, col).number_format = "yyyy-mm-dd"
        sheet.row_dimensions[row_number].height = 60 if item.investment_scope else 30

    widths = {
        "A": 18, "B": 13, "C": 14, "D": 13, "E": 15, "F": 14, "G": 14,
        "H": 15, "I": 15, "J": 12, "K": 12, "L": 12, "M": 12, "N": 12,
        "O": 13, "P": 16, "Q": 11, "R": 38, "S": 10,
    }
    for col, width in widths.items():
        sheet.column_dimensions[col].width = max(sheet.column_dimensions[col].width or 0, width)
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = f"A1:S{1 + len(rows)}"
    sheet.print_area = f"A1:S{1 + len(rows)}"
    sheet.page_setup.orientation = "landscape"
    sheet.page_setup.fitToWidth = 1
    sheet.sheet_properties.pageSetUpPr.fitToPage = True


def build_workbook(
    template_path: Path,
    output_path: Path,
    snapshots: list[StrategySnapshot],
    risk_rows: list[RiskMonitorRow],
    short_names: dict[str, str],
) -> Path:
    """复制并填充用户模板；不改变红色标题，缺失值保持为空。"""

    workbook = openpyxl.load_workbook(template_path)
    for sheet in list(workbook.worksheets):
        if sheet.title == "Sheet3" and sheet.max_row == 1 and sheet.max_column == 1 and sheet["A1"].value is None:
            workbook.remove(sheet)
    _populate_holdings_sheet(workbook["调仓情况"], snapshots, short_names)
    _populate_risk_sheet(workbook["收益与风险监控"], risk_rows)
    workbook.calculation.fullCalcOnLoad = True
    workbook.calculation.forceFullCalc = True
    workbook.calculation.calcMode = "auto"
    output_path.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(output_path)
    workbook.close()
    return output_path
