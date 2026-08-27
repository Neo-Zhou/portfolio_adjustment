from __future__ import annotations

from pathlib import Path

import win32com.client


FORMULA_ERRORS = ("#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A", "#NUM!")


def recalculate_render_verify(path: Path, preview_dir: Path) -> dict[str, object]:
    """用 Excel 从 Python 完成公式重算、错误扫描和逐表视觉预览。"""

    preview_dir.mkdir(parents=True, exist_ok=True)
    excel = win32com.client.DispatchEx("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False
    workbook = None
    formula_errors: list[str] = []
    previews: list[str] = []
    sheet_sizes: dict[str, dict[str, int]] = {}
    try:
        workbook = excel.Workbooks.Open(str(path), ReadOnly=False)
        excel.CalculateFullRebuild()
        workbook.Save()
        for index, sheet in enumerate(workbook.Worksheets, start=1):
            used = sheet.UsedRange
            sheet_sizes[sheet.Name] = {"rows": used.Rows.Count, "columns": used.Columns.Count}
            for token in FORMULA_ERRORS:
                found = used.Find(What=token, LookIn=-4163, LookAt=2)
                if found is not None:
                    formula_errors.append(f"{sheet.Name}!{found.Address(False, False)}={token}")

            used.CopyPicture(Appearance=1, Format=2)
            chart_object = sheet.ChartObjects().Add(0, 0, used.Width, used.Height)
            chart = chart_object.Chart
            chart.Paste()
            preview = preview_dir / f"{index:02d}_{sheet.Name}.png"
            chart.Export(str(preview), "PNG")
            chart_object.Delete()
            previews.append(str(preview))
    finally:
        if workbook is not None:
            workbook.Close(True)
        excel.Quit()

    return {"formula_errors": formula_errors, "previews": previews, "sheet_sizes": sheet_sizes}
