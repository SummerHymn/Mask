"""通用 Excel 表头与多级合并表头探测器（基于结构特征，不依赖硬编码行号）。"""

from __future__ import annotations

from dataclasses import dataclass, field
from typing import Dict, List, Optional, Tuple

from core.numeric import is_excel_error, is_formula


SUMMARY_MARKERS = ("总计", "合计", "小计", "total", "subtotal", "grand total")


class EmptySheetError(ValueError):
    """纯空白占位工作表（无任何非空单元格），用于与'非空但无可信表头'区分。"""


@dataclass
class HeaderDetection:
    header_rows: List[int]  # 1-based Excel 行号列表（多级表头如 [1, 2]）
    data_start_row: int  # 数据起始行（1-based）
    resolved_headers: Dict[int, str] = field(default_factory=dict)  # col_index -> 拼接后的规范列名
    confidence: float = 0.0
    reason: str = ""


def _is_summary_row(ws, row: int) -> bool:
    for c in range(1, min(ws.max_column, 10) + 1):
        val = ws.cell(row, c).value
        if isinstance(val, str):
            norm = val.strip().lower()
            if norm in SUMMARY_MARKERS:
                return True
    return False


def _row_header_score(ws, row: int, max_scan_col: int) -> Tuple[float, int, int]:
    """返回 (综合得分, 短文本数, 公式/纯数值数)。表头行通常为短文本且几乎不含公式。"""
    short_text = 0
    bad_cells = 0
    long_text = 0

    for c in range(1, max_scan_col + 1):
        val = ws.cell(row, c).value
        if val is None:
            continue
        if is_formula(val) or is_excel_error(val):
            bad_cells += 1
            continue
        if isinstance(val, (int, float)) and not isinstance(val, bool):
            bad_cells += 1
            continue
        if isinstance(val, str):
            s = val.strip()
            if not s:
                continue
            if len(s) <= 20:
                short_text += 1
            else:
                long_text += 1

    if short_text == 0:
        return -100.0, 0, bad_cells
    # 强惩罚包含公式或数值的行（数据行/合计行）
    score = short_text * 1.5 - bad_cells * 3.0 - long_text * 0.5
    if _is_summary_row(ws, row):
        score -= 20.0
    return score, short_text, bad_cells


def _build_merged_lookup(ws) -> Dict[Tuple[int, int], str]:
    """展开工作表所有合并单元格，使合并区内每个坐标都能取到锚点文本。"""
    lookup: Dict[Tuple[int, int], str] = {}
    for rng in ws.merged_cells.ranges:
        anchor_val = ws.cell(rng.min_row, rng.min_col).value
        if anchor_val is None:
            continue
        text = str(anchor_val).strip()
        if not text:
            continue
        for r in range(rng.min_row, rng.max_row + 1):
            for c in range(rng.min_col, rng.max_col + 1):
                lookup[(r, c)] = text
    return lookup


def detect_headers(ws, scan_rows: int = 10, max_scan_col: int = 60) -> HeaderDetection:
    """识别工作表的表头行（支持多级合并表头），跳过公式行/数据行/合计行。"""
    limit_row = min(ws.max_row, scan_rows)
    limit_col = min(ws.max_column, max_scan_col)

    if limit_row == 0 or limit_col == 0:
        raise EmptySheetError(f"工作表 '{ws.title}' 为空，无法定位表头。")

    has_any_non_empty = False
    for r in range(1, ws.max_row + 1):
        for c in range(1, ws.max_column + 1):
            v = ws.cell(r, c).value
            if v is not None and (not isinstance(v, str) or v.strip() != ""):
                has_any_non_empty = True
                break
        if has_any_non_empty:
            break
    if not has_any_non_empty:
        raise EmptySheetError(f"工作表 '{ws.title}' 为空，无法定位表头。")

    # 1. 利用 auto_filter / freeze_panes 作为强结构提示
    hint_row: Optional[int] = None
    if ws.auto_filter and ws.auto_filter.ref:
        ref = ws.auto_filter.ref.split(":")[0]
        digits = "".join(ch for ch in ref if ch.isdigit())
        if digits:
            hint_row = int(digits)
    elif ws.freeze_panes:
        digits = "".join(ch for ch in str(ws.freeze_panes) if ch.isdigit())
        if digits and int(digits) >= 2:
            hint_row = int(digits) - 1

    # 2. 对前 scan_rows 行评分（排除公式/纯数值/合计行）
    best_row = 1
    best_score = -999.0
    best_short = 0
    for r in range(1, limit_row + 1):
        score, short_cnt, bad_cnt = _row_header_score(ws, r, limit_col)
        if hint_row == r:
            score += 5.0
        if score > best_score:
            best_score = score
            best_row = r
            best_short = short_cnt

    if best_short == 0 or best_score < 0:
        raise ValueError(
            f"工作表 '{ws.title}' 未检测到可信表头行（最佳行 r{best_row} 得分={best_score:.1f}），拒绝覆写。"
        )

    # 3. 检查是否属于多级合并表头（向下扩展被合并区覆盖且非合计/非公式的紧邻行）
    header_rows = [best_row]
    for r in range(best_row + 1, min(ws.max_row, best_row + 2) + 1):
        if _is_summary_row(ws, r):
            break
        has_header_merge = any(
            rng.min_row <= best_row and rng.max_row >= r for rng in ws.merged_cells.ranges
        )
        if has_header_merge:
            _, s_cnt, b_cnt = _row_header_score(ws, r, limit_col)
            if s_cnt > 0 and b_cnt == 0:
                header_rows.append(r)

    # 4. 拼接每一列的规范表头（去重合并父子级）
    merged_lookup = _build_merged_lookup(ws)
    resolved: Dict[int, str] = {}
    for c in range(1, ws.max_column + 1):
        parts: List[str] = []
        for r in header_rows:
            val = merged_lookup.get((r, c))
            if val is None:
                raw = ws.cell(r, c).value
                if isinstance(raw, str) and raw.strip() and not is_formula(raw):
                    val = raw.strip()
            if val and val not in parts:
                parts.append(val)
        resolved[c] = "_".join(parts)

    # 5. 数据起始行：跳过紧跟表头后的汇总行（如总计行），避免覆写合计公式
    data_start = header_rows[-1] + 1
    while data_start <= ws.max_row and _is_summary_row(ws, data_start):
        data_start += 1

    reason = f"结构评分选中行 {header_rows}（score={best_score:.1f}）"
    if hint_row:
        reason += f"，结构提示行={hint_row}"
    if data_start > header_rows[-1] + 1:
        reason += f"，跳过汇总行至 r{data_start}"

    return HeaderDetection(
        header_rows=header_rows,
        data_start_row=data_start,
        resolved_headers=resolved,
        confidence=min(0.99, round(0.6 + min(best_score, 20) / 50.0, 2)),
        reason=reason,
    )
