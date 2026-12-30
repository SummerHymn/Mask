"""LLM 值视图结构净化（自 core.pipeline 拆出的无状态辅助；第一刀只搬位置，行为逐字不变）。"""

from __future__ import annotations

from typing import Dict, List

from openpyxl.cell.cell import MergedCell


ERROR_PLACEHOLDER = "NO_DATA"
_EXCEL_ERROR_LITERALS = {"#DIV/0!", "#N/A", "#VALUE!", "#REF!", "#NAME?", "#NUM!"}


def _cleanup_values_view_sheet(
    ws_vals,
    header_rows: List[int],
    placeholder: str = ERROR_PLACEHOLDER,
) -> Dict[str, int]:
    """仅对 LLM 值视图做结构净化：错误值 -> NO_DATA、补齐空表头 COL_XX、裁剪尾随全空行列。"""
    replaced_errors = 0
    filled_headers = 0
    trimmed_rows = 0
    trimmed_cols = 0

    max_r = ws_vals.max_row
    max_c = ws_vals.max_column

    for r in range(1, max_r + 1):
        for c in range(1, max_c + 1):
            cell = ws_vals.cell(r, c)
            if isinstance(cell, MergedCell):
                continue
            if isinstance(cell.value, str) and cell.value.strip().upper() in _EXCEL_ERROR_LITERALS:
                cell.value = placeholder
                replaced_errors += 1

    data_start = (header_rows[-1] + 1) if header_rows else 2
    primary_header_row = header_rows[-1] if header_rows else 1
    for c in range(1, max_c + 1):
        has_data = any(
            not isinstance(ws_vals.cell(r, c), MergedCell)
            and ws_vals.cell(r, c).value is not None
            and str(ws_vals.cell(r, c).value).strip() != ""
            for r in range(data_start, max_r + 1)
        )
        if not has_data:
            continue
        has_header = any(
            not isinstance(ws_vals.cell(hr, c), MergedCell)
            and ws_vals.cell(hr, c).value is not None
            and str(ws_vals.cell(hr, c).value).strip() != ""
            for hr in (header_rows or [1])
        )
        if not has_header:
            h_cell = ws_vals.cell(primary_header_row, c)
            if not isinstance(h_cell, MergedCell):
                h_cell.value = f"COL_{c:02d}"
                filled_headers += 1

    last_non_empty_row = 0
    for r in range(max_r, 0, -1):
        if any(
            not isinstance(ws_vals.cell(r, c), MergedCell)
            and ws_vals.cell(r, c).value is not None
            and str(ws_vals.cell(r, c).value).strip() != ""
            for c in range(1, max_c + 1)
        ):
            last_non_empty_row = r
            break
    if 0 < last_non_empty_row < max_r:
        trimmed_rows = max_r - last_non_empty_row
        ws_vals.delete_rows(last_non_empty_row + 1, trimmed_rows)
        max_r = last_non_empty_row

    last_non_empty_col = 0
    for c in range(max_c, 0, -1):
        if any(
            not isinstance(ws_vals.cell(r, c), MergedCell)
            and ws_vals.cell(r, c).value is not None
            and str(ws_vals.cell(r, c).value).strip() != ""
            for r in range(1, max_r + 1)
        ):
            last_non_empty_col = c
            break
    if 0 < last_non_empty_col < max_c:
        trimmed_cols = max_c - last_non_empty_col
        ws_vals.delete_cols(last_non_empty_col + 1, trimmed_cols)

    return {
        "replaced_errors": replaced_errors,
        "filled_headers": filled_headers,
        "trimmed_rows": trimmed_rows,
        "trimmed_cols": trimmed_cols,
    }
