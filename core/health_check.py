"""导出前 3 行自动体检红黄灯模块（纯 Python，无 GUI 依赖，供 CLI 与后续 GUI 共同复用）。"""

from __future__ import annotations

from dataclasses import asdict, dataclass
from pathlib import Path
from typing import Dict, List, Optional, Tuple

import openpyxl

from core.numeric import is_excel_error

_EXCEL_ERRORS = {"#DIV/0!", "#N/A", "#VALUE!", "#REF!", "#NAME?", "#NUM!"}
_LEVEL_ICON = {"GREEN": "[绿灯]", "YELLOW": "[黄灯]", "RED": "[红灯]"}


@dataclass
class HealthCheckItem:
    key: str
    name: str
    level: str  # "GREEN" | "YELLOW" | "RED"
    message: str

    def format_line(self) -> str:
        icon = _LEVEL_ICON.get(self.level, f"[{self.level}]")
        return f"  {icon} {self.name}：{self.message}"

    def to_dict(self) -> Dict[str, str]:
        return asdict(self)


def _scan_values_view_hygiene(wb_v) -> Tuple[int, int]:
    """扫描值视图工作簿的残留 Excel 错误值与首行为空的活跃列（只读；不关闭传入的工作簿）。"""
    residual_errors = 0
    empty_active_headers = 0
    for ws in wb_v.worksheets:
        max_row = ws.max_row
        max_col = ws.max_column
        for r in range(1, max_row + 1):
            for c in range(1, max_col + 1):
                v = ws.cell(r, c).value
                if isinstance(v, str) and (
                    v.strip().upper() in _EXCEL_ERRORS or is_excel_error(v.strip())
                ):
                    residual_errors += 1
        for c in range(1, max_col + 1):
            h_val = ws.cell(1, c).value
            has_header = h_val is not None and str(h_val).strip() != ""
            if has_header:
                continue
            has_data = any(
                ws.cell(r, c).value is not None and str(ws.cell(r, c).value).strip() != ""
                for r in range(2, max_row + 1)
            )
            if has_data:
                empty_active_headers += 1
    return residual_errors, empty_active_headers


def run_export_health_check(
    values_view_path: Optional[Path | str],
    summary_rows_by_sheet: Dict[str, List[int]],
    scale_groups: Dict[str, str],
    unresolved_formula_count: int = 0,
    warnings: Optional[List[str]] = None,
    summary_reconcile_errors: int = 0,
    values_view_workbook: Optional[object] = None,
) -> List[HealthCheckItem]:
    """对导出产物执行 3 项自动体检：汇总一致性 / 横向勾稽与缩放组 / 卫生检查。"""
    warn_list = warnings or []

    # 1) 汇总一致性
    total_summary_rows = sum(len(rows) for rows in summary_rows_by_sheet.values())
    if summary_reconcile_errors > 0:
        item_summary = HealthCheckItem(
            key="summary_consistency",
            name="汇总一致性",
            level="RED",
            message=f"发现 {summary_reconcile_errors} 处汇总行数值与明细求和不一致，建议核查后再外发",
        )
    elif total_summary_rows > 0:
        item_summary = HealthCheckItem(
            key="summary_consistency",
            name="汇总一致性",
            level="GREEN",
            message=f"已识别并核对 {total_summary_rows} 行顶部/中部/底部汇总行，明细勾稽正常",
        )
    else:
        item_summary = HealthCheckItem(
            key="summary_consistency",
            name="汇总一致性",
            level="GREEN",
            message="未检测到汇总行，明细区可直接使用",
        )

    # 2) 横向勾稽与缩放组
    distinct_groups = sorted({g for g in scale_groups.values() if g and g != "-"})
    if unresolved_formula_count > 0:
        item_group = HealthCheckItem(
            key="group_reconciliation",
            name="横向勾稽",
            level="YELLOW",
            message=(
                f"存在 {unresolved_formula_count} 个无缓存复杂公式格（已在值视图置空）；"
                f"共 {len(distinct_groups)} 个缩放组（已写入指引防跨组相加）"
            ),
        )
    elif len(distinct_groups) > 1:
        item_group = HealthCheckItem(
            key="group_reconciliation",
            name="横向勾稽",
            level="GREEN",
            message=f"同组公式自洽，共 {len(distinct_groups)} 个独立缩放组（已在指引标注禁跨组相加）",
        )
    else:
        item_group = HealthCheckItem(
            key="group_reconciliation",
            name="横向勾稽",
            level="GREEN",
            message="缩放组与公式勾稽自洽",
        )

    # 3) 卫生检查（错误值残留 / 空表头 / 指引反向泄密拦截）
    residual_errors = 0
    empty_active_headers = 0
    if values_view_workbook is not None:
        # P1-2b：直接复用内存中已保存的 wb_vals，省去一次重读（旧 values_view_path 入口行为不变）
        residual_errors, empty_active_headers = _scan_values_view_hygiene(values_view_workbook)
    elif values_view_path is not None and Path(values_view_path).exists():
        wb_v = openpyxl.load_workbook(str(values_view_path), data_only=True)
        try:
            residual_errors, empty_active_headers = _scan_values_view_hygiene(wb_v)
        finally:
            wb_v.close()

    leak_redacted = any("GUIDE_LEAK_REDACTED" in w for w in warn_list)
    header_above_kv = any("HEADER_ABOVE_KV_FOUND" in w for w in warn_list)
    skipped_unheadered = any("SKIPPED_UNHEADERED_SHEET" in w for w in warn_list)
    if residual_errors > 0 or leak_redacted or header_above_kv or skipped_unheadered:
        parts = []
        if residual_errors > 0:
            parts.append(f"残留 {residual_errors} 个 Excel 错误值")
        if leak_redacted:
            parts.append("指引曾触发反向泄密拦截并已脱敏")
        if header_above_kv:
            parts.append("表头上方 KV 区命中疑似敏感字段/标签（请复核）")
        if skipped_unheadered:
            parts.append("存在跳过表头探测的工作表（已原样保留，请人工复核）")
        item_hygiene = HealthCheckItem(
            key="hygiene_check",
            name="卫生检查",
            level="RED" if residual_errors > 0 else "YELLOW",
            message="；".join(parts),
        )
    elif empty_active_headers > 0:
        item_hygiene = HealthCheckItem(
            key="hygiene_check",
            name="卫生检查",
            level="YELLOW",
            message=f"值视图存在 {empty_active_headers} 个首行为空的活跃列（如为多级表头属正常）",
        )
    else:
        item_hygiene = HealthCheckItem(
            key="hygiene_check",
            name="卫生检查",
            level="GREEN",
            message="无残留错误值、无空表头活跃列、指引通过零泄露检查",
        )

    return [item_summary, item_group, item_hygiene]
