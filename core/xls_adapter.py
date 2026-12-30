"""纯 Python 离线 .xls -> .xlsx 适配模块（基于 xlrd，不依赖 LibreOffice/Excel）。

能力边界：
- xlrd 2.x 仅读取 .xls 的缓存值，不保留公式文本；调用方需显式发出 XLS_VALUES_ONLY_CONVERTED 告警。
- 自动还原日期类型（datetime/date）、布尔值、标准错误字面量与合并单元格（0-based 半开 -> 1-based 闭区间）。
- 自动按最后非空单元格裁剪尾随全空行列，消除 256 列脏边界。
"""

from __future__ import annotations

import datetime as _dt
from pathlib import Path
from typing import Dict, List, Tuple

import openpyxl


def _is_non_empty_cell(ctype: int, value: object, xlrd_mod) -> bool:
    if ctype in (xlrd_mod.XL_CELL_EMPTY, xlrd_mod.XL_CELL_BLANK):
        return False
    if ctype == xlrd_mod.XL_CELL_TEXT and isinstance(value, str):
        return value.strip() != ""
    return value is not None


def _compute_effective_bounds(sheet, xlrd_mod) -> Tuple[int, int]:
    """返回有效 (eff_rows, eff_cols)（0-based count，跳过尾随全空行与全空列）。"""
    max_r = -1
    max_c = -1
    for r in range(sheet.nrows):
        row_types = sheet.row_types(r)
        row_values = sheet.row_values(r)
        row_last_c = -1
        for c in range(len(row_types) - 1, -1, -1):
            if _is_non_empty_cell(row_types[c], row_values[c], xlrd_mod):
                row_last_c = c
                break
        if row_last_c >= 0:
            max_r = r
            if row_last_c > max_c:
                max_c = row_last_c
    if max_r < 0 or max_c < 0:
        return 0, 0
    return max_r + 1, max_c + 1


def _convert_cell_value(ctype: int, value: object, datemode: int, xlrd_mod) -> object:
    if ctype in (xlrd_mod.XL_CELL_EMPTY, xlrd_mod.XL_CELL_BLANK):
        return None
    if ctype == xlrd_mod.XL_CELL_DATE:
        try:
            dt_val = xlrd_mod.xldate.xldate_as_datetime(value, datemode)
            if (
                isinstance(dt_val, _dt.datetime)
                and dt_val.hour == 0
                and dt_val.minute == 0
                and dt_val.second == 0
                and dt_val.microsecond == 0
            ):
                return dt_val.date()
            return dt_val
        except Exception:
            return str(value)
    if ctype == xlrd_mod.XL_CELL_BOOLEAN:
        return bool(value)
    if ctype == xlrd_mod.XL_CELL_ERROR:
        code = int(value) if isinstance(value, (int, float)) else -1
        return xlrd_mod.error_text_from_code.get(code, "#VALUE!")
    return value


def convert_xls_to_xlsx(xls_path: Path | str, xlsx_path: Path | str) -> Dict[str, object]:
    """将 .xls 文件离线转换为等效的 .xlsx 文件，返回各工作表裁剪与合并统计。"""
    try:
        import xlrd  # noqa: PLC0415
    except ImportError as exc:
        raise ImportError(
            "读取 .xls 文件需要安装 xlrd（pip install xlrd==2.0.2）。"
        ) from exc

    xls_path = Path(xls_path)
    xlsx_path = Path(xlsx_path)
    xlsx_path.parent.mkdir(parents=True, exist_ok=True)

    try:
        book = xlrd.open_workbook(str(xls_path), formatting_info=True)
    except Exception:
        # 少数老式/非标准 .xls 不支持 formatting_info=True，降级为纯值读取
        book = xlrd.open_workbook(str(xls_path), formatting_info=False)

    wb_out = openpyxl.Workbook()
    # 移除默认空 Sheet，按原顺序逐一创建
    if wb_out.worksheets:
        wb_out.remove(wb_out.worksheets[0])

    sheet_stats: List[Dict[str, object]] = []
    try:
        for src_sheet in book.sheets():
            ws_out = wb_out.create_sheet(title=src_sheet.name)
            eff_rows, eff_cols = _compute_effective_bounds(src_sheet, xlrd)

            for r in range(eff_rows):
                row_types = src_sheet.row_types(r)
                row_values = src_sheet.row_values(r)
                for c in range(eff_cols):
                    if c >= len(row_types):
                        continue
                    out_val = _convert_cell_value(row_types[c], row_values[c], book.datemode, xlrd)
                    if out_val is not None:
                        ws_out.cell(r + 1, c + 1, value=out_val)

            merged_applied = 0
            for rlo, rhi, clo, chi in getattr(src_sheet, "merged_cells", ()) or ():
                if eff_rows == 0 or eff_cols == 0:
                    continue
                if rlo >= eff_rows or clo >= eff_cols:
                    continue
                end_r = min(rhi, eff_rows)
                end_c = min(chi, eff_cols)
                start_r = rlo + 1
                start_c = clo + 1
                if end_r < start_r or end_c < start_c:
                    continue
                if end_r == start_r and end_c == start_c:
                    continue
                ws_out.merge_cells(
                    start_row=start_r,
                    start_column=start_c,
                    end_row=end_r,
                    end_column=end_c,
                )
                merged_applied += 1

            sheet_stats.append(
                {
                    "name": src_sheet.name,
                    "raw_rows": src_sheet.nrows,
                    "raw_cols": src_sheet.ncols,
                    "trimmed_rows": eff_rows,
                    "trimmed_cols": eff_cols,
                    "merged_count": merged_applied,
                }
            )
    finally:
        if hasattr(book, "release_resources"):
            book.release_resources()

    wb_out.save(str(xlsx_path))
    wb_out.close()

    return {
        "sheet_count": len(sheet_stats),
        "datemode": book.datemode,
        "sheets": sheet_stats,
    }
