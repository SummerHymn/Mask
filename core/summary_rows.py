"""工作表汇总行探测（自 core.pipeline 拆出的无状态辅助；第一刀只搬位置，行为逐字不变）。"""

from __future__ import annotations

import re
from typing import List, Tuple


SUMMARY_KEYWORDS: Tuple[str, ...] = (
    "合计",
    "总计",
    "小计",
    "汇总",
    "grand total",
    "grand totals",
    "subtotal",
    "subtotals",
    "total",
    "totals",
)

_CN_SUMMARY_SUFFIXES: Tuple[str, ...] = ("合计", "小计", "总计", "汇总")
_SUMMARY_MAX_LABEL_LEN = 32

_AGG_FORMULA_RE = re.compile(
    r"^=\s*(?:SUM|SUMIFS|SUMIF|SUBTOTAL|AVERAGE|COUNT|COUNTA)\s*\(",
    re.IGNORECASE,
)


def _is_summary_label(value: object) -> bool:
    if not isinstance(value, str):
        return False
    norm = value.strip()
    if not norm or norm.startswith("="):
        return False
    low = norm.lower()
    for kw in SUMMARY_KEYWORDS:
        # 严格边界：仅匹配精确词或后跟冒号/括号，避免误判 "Total Care Supplier" 等英文实体
        if (
            low == kw
            or low.startswith(kw + "：")
            or low.startswith(kw + ":")
            or low.startswith(kw + "（")
            or low.startswith(kw + "(")
        ):
            return True
    # 中文汇总后缀匹配：如“流动资产合计”“现金流入小计”“资产合计、负债和所有者权益（或股东权益）总计”
    # 限制长度并排除校验提示/说明句，防止误伤长描述文本
    if len(norm) <= _SUMMARY_MAX_LABEL_LEN and "提示" not in norm and "不等" not in norm:
        for suf in _CN_SUMMARY_SUFFIXES:
            if norm.endswith(suf):
                return True
    return False


def _is_aggregate_only_row(row_vals: List[object]) -> bool:
    """识别无文字标签、仅含聚合公式（如 SUM/SUMIFS/SUBTOTAL）的尾部汇总行。"""
    has_agg_formula = False
    for v in row_vals:
        if v is None:
            continue
        if isinstance(v, str):
            s = v.strip()
            if not s:
                continue
            if _AGG_FORMULA_RE.match(s):
                has_agg_formula = True
                continue
            if _is_summary_label(s):
                continue
            # 含其它非空文字/非聚合公式，视为普通数据行
            return False
        elif isinstance(v, (int, float)) and not isinstance(v, bool):
            continue
        else:
            return False
    return has_agg_formula


def detect_leading_summary_rows(ws, data_start_row: int, max_scan_head: int = 2) -> List[int]:
    """检测紧跟表头下方的顶部汇总/总计行（如总计行置于数据首行），遇普通数据行即停。"""
    if ws.max_row < data_start_row or max_scan_head <= 0:
        return []
    found: List[int] = []
    upper_bound = min(ws.max_row, data_start_row + max_scan_head - 1)
    for r in range(data_start_row, upper_bound + 1):
        row_vals = [ws.cell(r, c).value for c in range(1, ws.max_column + 1)]
        if not any(v is not None and str(v).strip() != "" for v in row_vals):
            if found:
                break
            continue
        if any(_is_summary_label(v) for v in row_vals) or _is_aggregate_only_row(row_vals):
            found.append(r)
        else:
            break
    return found


def detect_summary_rows(ws, data_start_row: int, max_scan_tail: int = 20) -> List[int]:
    """检测工作表尾部的汇总/小计/总计行（扫描整行标签或无标签聚合公式行，遇普通数据行即停）。"""
    max_row = ws.max_row
    if max_row < data_start_row:
        return []
    max_col = ws.max_column
    last_non_empty = 0
    for r in range(max_row, data_start_row - 1, -1):
        if any(
            ws.cell(r, c).value is not None and str(ws.cell(r, c).value).strip() != ""
            for c in range(1, max_col + 1)
        ):
            last_non_empty = r
            break
    if last_non_empty < data_start_row:
        return []

    found: List[int] = []
    lower_bound = max(data_start_row, last_non_empty - max_scan_tail + 1)
    for r in range(last_non_empty, lower_bound - 1, -1):
        row_vals = [ws.cell(r, c).value for c in range(1, max_col + 1)]
        if not any(v is not None and str(v).strip() != "" for v in row_vals):
            if found:
                break
            continue
        if any(_is_summary_label(v) for v in row_vals) or _is_aggregate_only_row(row_vals):
            found.append(r)
        else:
            break
    return sorted(found)


def detect_mid_summary_rows(ws, data_start_row: int) -> List[int]:
    """扫描数据区全表（含中部）识别汇总/小计/总计行及纯聚合公式行，不因遇普通数据行而中断。"""
    max_row = ws.max_row
    max_col = ws.max_column
    if max_row < data_start_row or max_col <= 0:
        return []
    found: List[int] = []
    for r in range(data_start_row, max_row + 1):
        row_vals = [ws.cell(r, c).value for c in range(1, max_col + 1)]
        if not any(v is not None and str(v).strip() != "" for v in row_vals):
            continue
        if any(_is_summary_label(v) for v in row_vals) or _is_aggregate_only_row(row_vals):
            found.append(r)
    return found
