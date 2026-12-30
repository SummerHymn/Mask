"""Mask01 V0.2.1 端到端 Excel 脱敏管线：结构化表头探测 + 全局唯一令牌 + 分 Sheet 审计 + 模糊警示。"""

from __future__ import annotations

import random
import re
import tempfile
from pathlib import Path
from typing import Dict, List, Optional, Tuple

import openpyxl
from openpyxl.cell.cell import MergedCell
from openpyxl.utils import column_index_from_string

from core.classifier import ColumnClassifier, ColumnDecision
from core.fuzzy_alert import FuzzyAlert, find_similar_entities
from core.header_detector import EmptySheetError, detect_headers
from core.health_check import run_export_health_check
from core.numeric import is_formula, sample_scale_factor, scale_value, validate_scale_factor
from core.text_scrubber import TextScrubber
from core.tokenizer import Tokenizer
from core.vault import Vault
from core.xls_adapter import convert_xls_to_xlsx


# --- 第一刀拆分后的显式 re-export：既有 from core.pipeline import <符号> 路径保持同一对象 ---
from core.formula_eval import (
    _CELL_REF_RE,
    _COMPOSITE_RATIO_RE,
    _CROSS_SHEET_CELL_RE,
    _IF_OR_ROUND_RE,
    _QUOTED_STR_RE,
    _RANGE_REF_RE,
    _SIMPLE_DIV_RE,
    _SIMPLE_MUL_RE,
    _SIMPLE_SUM_RE,
    _SINGLE_CELL_REF_RE,
    _eval_add_sub_expr,
    _eval_if_args,
    _eval_if_round_formula,
    _eval_scalar_expr,
    _eval_simple_concat,
    _eval_simple_div,
    _eval_simple_mul,
    _eval_simple_sum,
    _extract_formula_skeletons,
    _infer_formula_col_factor,
    _split_top_level_args,
    _strip_outer_func,
    assign_scale_groups,
    split_formula_columns,
)
from core.guides import (
    _collect_emitted_token_prefixes,
    _infer_semantic_role,
    _load_scale_group_labels,
    scrub_guide_leaks,
)
from core.summary_rows import (
    _AGG_FORMULA_RE,
    _CN_SUMMARY_SUFFIXES,
    _SUMMARY_MAX_LABEL_LEN,
    SUMMARY_KEYWORDS,
    _is_aggregate_only_row,
    _is_summary_label,
    detect_leading_summary_rows,
    detect_mid_summary_rows,
    detect_summary_rows,
)
from core.values_view import (
    _EXCEL_ERROR_LITERALS,
    ERROR_PLACEHOLDER,
    _cleanup_values_view_sheet,
)


STANDARD_FIELD_MAPPING: Dict[str, str] = {
    "供应商": "supplier",
    "供应商名称": "supplier",
    "饮片厂": "supplier",
    "生产企业": "supplier",
    "客户": "customer",
    "客户名称": "customer",
    "品种": "drug_name",
    "药材": "drug_name",
    "品名": "drug_name",
    "通用名": "drug_name",
    "采购数量": "quantity",
    "数量": "quantity",
    "入库数量": "quantity",
    "单价": "unit_price",
    "含税单价": "unit_price",
    "金额": "amount",
    "采购金额": "amount",
    "价税合计": "amount",
    "批次": "batch_no",
    "批号": "batch_no",
    "合格率": "pass_rate",
    "一次合格率": "pass_rate",
    "一次性合格率": "pass_rate",
    "采购员": "buyer",
    "经办人": "buyer",
    "组别": "group",
    "组名": "group",
    "部门": "group",
    "日期": "date",
    "采购日期": "date",
    "备注": "note",
    "说明": "note",
}

STANDARD_FIELD_ROUTING: Dict[str, Tuple[str, str, str, str]] = {
    # canonical -> (category, domain, prefix, action)
    "supplier": ("ORG_SUP", "ORG_SUP", "SUP", "TOKENIZE"),
    "customer": ("ORG_CUS", "ORG_CUS", "CUS", "TOKENIZE"),
    "drug_name": ("PHARMA_ENTITY", "PHARMA_ENTITY", "DRUG", "TOKENIZE"),
    "buyer": ("PERSON", "PERSON", "PER", "TOKENIZE"),
    "group": ("ORG_GRP", "ORG_GRP", "GRP", "TOKENIZE"),
    "batch_no": ("BATCH_NO", "BATCH_NO", "BAT", "TOKENIZE"),
    "note": ("NOTE", "NOTE", "NOTE", "TOKENIZE"),
    "quantity": ("NUMERIC_QTY", "", "", "SCALE"),
    "unit_price": ("NUMERIC_PRICE", "", "", "SCALE"),
    "amount": ("NUMERIC_AMOUNT", "", "", "SCALE"),
    "pass_rate": ("RATE_RATIO", "", "", "KEEP"),
    "date": ("DATE", "", "", "KEEP"),
}


def normalize_headers(
    headers: Dict[int, str],
    field_mapping: Optional[Dict[str, str]] = None,
) -> Dict[int, str]:
    """使用显式字段映射字典将原始表头归一化为标准字段名；未命中项保留去除空白后的原名。"""
    mapping = STANDARD_FIELD_MAPPING if field_mapping is None else field_mapping
    normalized: Dict[int, str] = {}
    for col_idx, raw_header in headers.items():
        clean = "" if raw_header is None else str(raw_header).strip()
        if not clean:
            normalized[col_idx] = ""
            continue
        if clean in mapping:
            normalized[col_idx] = mapping[clean]
        elif clean.lower() in mapping:
            normalized[col_idx] = mapping[clean.lower()]
        else:
            normalized[col_idx] = clean
    return normalized


_GENERIC_FINANCIAL_HEADERS = frozenset({
    "资产",
    "负债",
    "负债和所有者权益",
    "负债和所有者权益（或股东权益）",
    "负债和所有者权益(或股东权益)",
    "所有者权益",
    "所有者权益（或股东权益）",
    "所有者权益(或股东权益)",
    "行次",
    "年初数",
    "期末数",
    "期初数",
    "期初余额",
    "期末余额",
    "年初余额",
    "年末余额",
    "本月数",
    "本年累计",
    "本年累计数",
    "上期数",
    "本期数",
    "上年同期",
    "上年数",
    "金额",
    "项目",
    "序号",
    "单位",
    "科目",
    "科目名称",
    "科目编码",
    "借方",
    "贷方",
    "余额",
    "备注",
})


def _is_generic_financial_header(header_val: object) -> bool:
    if not isinstance(header_val, str):
        return False
    clean = re.sub(r"\s+", "", header_val).strip()
    return clean in _GENERIC_FINANCIAL_HEADERS


_HEADER_ABOVE_TAX_ID_RE = re.compile(
    r"(?<![0-9A-Za-z])(?=[0-9A-Z]*[0-9])[0-9A-Z]{15,20}(?![0-9A-Za-z])"
)
_HEADER_ABOVE_KV_LABELS: Tuple[str, ...] = (
    "纳税人识别号",
    "纳税人名称",
    "编制单位",
    "制表人",
    "企业负责人",
    "会计机构负责人",
    "审核",
    "经办",
    "Employee Name",
    "Employee ID",
    "Authorized By",
)


def _scan_and_mask_header_above(
    ws,
    ws_vals,
    first_header_row: int,
    scrubber: TextScrubber,
    tokenizer: Tokenizer,
    warnings: List[str],
) -> int:
    """扫描表头行上方 KV 区（1 .. first_header_row - 1）：能明确脱敏的就地脱敏，否则告警。"""
    if first_header_row <= 1:
        return 0
    hits = 0
    for r in range(1, first_header_row):
        for c in range(1, ws.max_column + 1):
            cell = ws.cell(r, c)
            if isinstance(cell, MergedCell) or not isinstance(cell.value, str):
                continue
            raw_text = cell.value
            if not raw_text.strip() or is_formula(raw_text):
                continue

            updated = raw_text
            changed = False

            # 1) TextScrubber 正则扫描（手机号/身份证/邮箱/座机等）
            res = scrubber.scrub(updated)
            if res.total_hits > 0:
                updated = res.text
                changed = True
                hits += res.total_hits

            # 2) 税号/统一社会信用代码（15~20 位数字字母串）
            def _mask_tax(match: re.Match) -> str:
                nonlocal changed, hits
                changed = True
                hits += 1
                return tokenizer.tokenize("TAX_ID", match.group(0), "TAX")

            updated = _HEADER_ABOVE_TAX_ID_RE.sub(_mask_tax, updated)

            # 3) 常见 KV 标签检测：同行 "标签：值" 可直接脱敏值部分；否则记 HEADER_ABOVE_KV_FOUND 告警
            low = updated.lower()
            matched_label = None
            for lbl in _HEADER_ABOVE_KV_LABELS:
                if lbl.lower() in low:
                    matched_label = lbl
                    break
            if matched_label is not None:
                kv_match = re.search(
                    re.escape(matched_label) + r"\s*[:：]\s*(.+)$",
                    updated,
                    flags=re.IGNORECASE,
                )
                if kv_match:
                    kv_val = kv_match.group(1).strip()
                    is_placeholder = kv_val.startswith("${") and kv_val.endswith("}")
                    already_masked = bool(re.match(r"^(?:TAX|KV|NOTE|ID|SUP|ORG|PER|\[)_?", kv_val))
                    if kv_val and not is_placeholder and not already_masked:
                        tok = tokenizer.tokenize("HEADER_KV", kv_val, "KV")
                        updated = updated[: kv_match.start(1)] + tok + updated[kv_match.end(1) :]
                        changed = True
                        hits += 1
                    elif is_placeholder or not kv_val:
                        warnings.append(
                            f"HEADER_ABOVE_KV_FOUND: {ws.title}!R{r}C{c} 命中表头前 KV 标签 '{matched_label}'（占位或空值，请复核）"
                        )
                else:
                    warnings.append(
                        f"HEADER_ABOVE_KV_FOUND: {ws.title}!R{r}C{c} 命中表头前 KV 标签 '{matched_label}'（边界无法自动确定，请复核）"
                    )

            if changed and updated != raw_text:
                cell.value = updated
                if ws_vals is not None:
                    v_cell = ws_vals.cell(r, c)
                    if not isinstance(v_cell, MergedCell):
                        v_cell.value = updated
    return hits


def desensitize_xlsx(
    input_path: Path | str,
    output_path: Path | str,
    vault_path: Path | str,
    audit_path: Path | str,
    howtoread_path: Optional[Path | str] = None,
    scale_factor: Optional[float] = None,
    include_column_meaning: bool = False,
    export_values_view: bool = True,
    field_mapping: Optional[Dict[str, str]] = None,
    multi_group_scaling: bool = False,
    rng: Optional[random.Random] = None,
    include_sheets: Optional[List[str]] = None,
    round_ratios: Optional[int] = None,
) -> Dict[str, object]:
    """对 .xlsx 执行结构化表头识别 -> 列路由 -> 全局唯一令牌化 / 分组缩放 -> 模糊警示 -> 分 Sheet 导出（可选 LLM 值视图）。"""
    if round_ratios is not None and (isinstance(round_ratios, bool) or not isinstance(round_ratios, int) or round_ratios < 0 or round_ratios > 10):
        raise ValueError(f"round_ratios must be an integer between 0 and 10, got {round_ratios!r}")
    use_multi_group = multi_group_scaling or (scale_factor is None)
    fixed_scale_factor: Optional[float] = None
    if scale_factor is not None:
        fixed_scale_factor = validate_scale_factor(scale_factor)
    used_random_factors: set[float] = set()
    group_factor_cache: Dict[str, float] = {}

    def _resolve_group_factor(group_id: str) -> float:
        if not use_multi_group and fixed_scale_factor is not None:
            return fixed_scale_factor
        if group_id not in group_factor_cache:
            sampled = sample_scale_factor(rng=rng)
            for _ in range(20):
                if sampled not in used_random_factors:
                    break
                sampled = sample_scale_factor(rng=rng)
            used_random_factors.add(sampled)
            group_factor_cache[group_id] = sampled
        return group_factor_cache[group_id]

    input_path = Path(input_path)
    orig_input_name = input_path.name
    output_path = Path(output_path)
    if output_path.suffix.lower() == ".xls":
        output_path = output_path.with_suffix(".xlsx")
    audit_path = Path(audit_path)
    howtoread_path = Path(howtoread_path) if howtoread_path else output_path.parent / "howtoread_local.md"
    values_view_path = output_path.with_name(f"{output_path.stem}_values_for_llm{output_path.suffix}")

    output_path.parent.mkdir(parents=True, exist_ok=True)
    audit_path.parent.mkdir(parents=True, exist_ok=True)
    howtoread_path.parent.mkdir(parents=True, exist_ok=True)

    xls_tmp_dir: Optional[tempfile.TemporaryDirectory] = None
    xls_warning: Optional[str] = None
    xls_convert_meta: Optional[Dict[str, object]] = None
    effective_input_path = input_path
    try:
        if input_path.suffix.lower() == ".xls":
            xls_tmp_dir = tempfile.TemporaryDirectory(prefix="mask_xls_")
            tmp_xlsx_path = Path(xls_tmp_dir.name) / f"{input_path.stem}.xlsx"
            xls_convert_meta = convert_xls_to_xlsx(input_path, tmp_xlsx_path)
            effective_input_path = tmp_xlsx_path
            xls_warning = (
                f"XLS_VALUES_ONLY_CONVERTED: 原文件 '{orig_input_name}' 为 .xls 老格式，"
                "已通过 xlrd 离线转换为临时 .xlsx（仅保留缓存值、不含公式），请核对汇总行与计算列"
            )

        wb = openpyxl.load_workbook(str(effective_input_path), data_only=False)
        # P1-2a：仅值视图不解析/写出外部链接（LLM 值视图自包含）；公式版 wb 保持原外部链接行为
        wb_vals = openpyxl.load_workbook(str(effective_input_path), data_only=True, keep_links=False) if export_values_view else None
    finally:
        if xls_tmp_dir is not None:
            xls_tmp_dir.cleanup()
    if include_sheets is not None:
        keep_set = {s.strip() for s in include_sheets if isinstance(s, str) and s.strip()}
        matched = [ws.title for ws in wb.worksheets if ws.title in keep_set]
        if not matched:
            raise ValueError(f"include_sheets did not match any sheet in workbook: {sorted(keep_set)}")
        for ws_drop in list(wb.worksheets):
            if ws_drop.title not in keep_set:
                wb.remove(ws_drop)
        if wb_vals is not None:
            for ws_drop in list(wb_vals.worksheets):
                if ws_drop.title not in keep_set:
                    wb_vals.remove(ws_drop)
    scrubber = TextScrubber()
    classifier = ColumnClassifier(scrubber=scrubber)

    # (sheet_title, decision, masked_header, replaced_count, has_formula)
    audit_records: List[Tuple[str, ColumnDecision, str, int, bool]] = []
    sheet_meta: Dict[str, Tuple[List[int], int, str]] = {}
    formula_columns_by_sheet: Dict[str, List[int]] = {}
    normalized_headers_by_sheet: Dict[str, Dict[int, str]] = {}
    summary_rows_by_sheet: Dict[str, List[int]] = {}
    formula_skeletons_by_sheet: Dict[str, Dict[int, str]] = {}
    sum_ref_cols_by_sheet: Dict[str, set[int]] = {}
    unresolved_formula_cells: List[Tuple[str, int, int, str]] = []
    recomputed_concat_cells: set[Tuple[str, int, int]] = set()
    deferred_cross_sheet_if_cells: List[Tuple[object, object, str, int, int, str, object, Optional[float], Dict[int, str]]] = []
    warnings: List[str] = []
    if xls_warning is not None:
        warnings.append(xls_warning)
        warnings.append(
            "XLS_SAME_SHEET_GROUP: 因源 .xls 文件不含公式依赖信息，同表 SCALE 列已默认归入同一缩放组以保留表内加减勾稽"
        )
    free_text_hits = 0
    regex_fallback_hits = 0

    with Vault(vault_path) as vault:
        # P1-1：整次运行原子事务——本 run 的全部 DB 写入延迟到成功末尾一次提交，任何异常由 Vault.__exit__ 整批回滚
        vault.begin_batch()
        tokenizer = Tokenizer(vault)

        # Pass 1: 先对所有 sheet 做表头探测 + 分类 + TOKENIZE / SCALE
        per_sheet_plans = []
        for ws in wb.worksheets:
            try:
                hdet = detect_headers(ws)
            except EmptySheetError:
                warnings.append(
                    f"SKIPPED_EMPTY_SHEET: 工作表 '{ws.title}' 为纯空白占位表，已跳过脱敏处理"
                )
                continue
            except ValueError as exc:
                warnings.append(
                    f"SKIPPED_UNHEADERED_SHEET: 工作表 '{ws.title}' 未检测到可信表头行，已跳过自动化脱敏并原样保留（{exc}）"
                )
                continue
            sheet_meta[ws.title] = (hdet.header_rows, hdet.data_start_row, hdet.reason)
            normalized_headers_by_sheet[ws.title] = normalize_headers(hdet.resolved_headers, field_mapping=field_mapping)
            after_header_row = hdet.header_rows[-1] + 1 if hdet.header_rows else hdet.data_start_row
            head_scan_span = max(2, hdet.data_start_row - after_header_row)
            leading_summary_rows = detect_leading_summary_rows(ws, after_header_row, max_scan_head=head_scan_span)
            mid_summary_rows = detect_mid_summary_rows(ws, hdet.data_start_row)
            trailing_summary_rows = detect_summary_rows(ws, hdet.data_start_row)
            summary_rows = sorted(set(leading_summary_rows) | set(mid_summary_rows) | set(trailing_summary_rows))
            summary_rows_by_sheet[ws.title] = summary_rows
            summary_row_set = set(summary_rows)

            ws_vals = wb_vals[ws.title] if wb_vals is not None else None
            if hdet.header_rows and hdet.header_rows[0] > 1:
                free_text_hits += _scan_and_mask_header_above(
                    ws, ws_vals, hdet.header_rows[0], scrubber, tokenizer, warnings
                )

            decisions: List[ColumnDecision] = []
            norm_headers = normalized_headers_by_sheet[ws.title]
            for c in range(1, ws.max_column + 1):
                header = hdet.resolved_headers.get(c, "")
                samples = [
                    ws.cell(r, c).value
                    for r in range(hdet.data_start_row, min(ws.max_row + 1, hdet.data_start_row + 100))
                ]
                canon = norm_headers.get(c, "")
                if (
                    canon in STANDARD_FIELD_ROUTING
                    and any(s is not None and str(s).strip() != "" for s in samples)
                ):
                    cat, dom, pref, act = STANDARD_FIELD_ROUTING[canon]
                    decisions.append(
                        ColumnDecision(
                            col_index=c,
                            header=header,
                            category=cat,
                            action=act,
                            domain=dom,
                            prefix=pref,
                            reason=f"explicit field_mapping: {canon}",
                        )
                    )
                else:
                    dec = classifier.classify(c, header, samples)
                    if "ID_SHAPE_GUARD" in dec.reason:
                        warnings.append(f"ID_SHAPE_GUARD: {ws.title}!C{c} {dec.reason}")
                    decisions.append(dec)
            decisions = classifier.apply_neighbor_context(decisions)

            masked_headers: Dict[int, str] = {}
            replaced_counts: Dict[int, int] = {}
            col_factors: Dict[int, float] = {}
            formula_cols, value_cols = split_formula_columns(ws, hdet.data_start_row, ws.max_column)
            formula_columns_by_sheet[ws.title] = sorted(formula_cols)
            ws_vals = wb_vals[ws.title] if wb_vals is not None else None
            dec_by_col: Dict[int, ColumnDecision] = {}

            for dec in decisions:
                c = dec.col_index
                if dec.action == "SKIP_EMPTY":
                    continue
                dec_by_col[c] = dec
                masked_h = f"COL_{c:02d}"
                masked_headers[c] = masked_h

                # 记录表头映射到 vault.db（带 sheet 前缀避免同名表头冲突）
                if dec.header and not dec.header.startswith("<COL_"):
                    vault.conn.execute(
                        "INSERT OR IGNORE INTO token_map (domain, raw_value, token) VALUES (?, ?, ?)",
                        ("__HEADER__", f"{ws.title}:{dec.header}", f"{ws.title}!{masked_h}"),
                    )

            scale_cols = [c for c, dec in dec_by_col.items() if dec.action == "SCALE"]
            col_groups = assign_scale_groups(
                ws,
                scale_cols,
                formula_cols,
                data_start_row=hdet.data_start_row,
                same_sheet_group=(xls_convert_meta is not None),
            )

            # Pass 1a: 纯字面量列 (value_cols) — 先完成所有缩放/令牌化，建立基础缩放因子表
            for c in sorted(value_cols):
                dec = dec_by_col.get(c)
                if dec is None:
                    continue
                masked_h = masked_headers[c]
                count = 0
                if dec.action == "TOKENIZE":
                    domain = dec.domain or dec.category
                    prefix = dec.prefix or "ENT"
                    for r in range(hdet.data_start_row, ws.max_row + 1):
                        if r in summary_row_set:
                            continue
                        cell = ws.cell(r, c)
                        if isinstance(cell, MergedCell):
                            continue
                        if cell.value is not None and str(cell.value).strip() != "":
                            new_val = tokenizer.tokenize(domain, cell.value, prefix)
                            if new_val != cell.value:
                                cell.value = new_val
                                count += 1
                            if ws_vals is not None:
                                v_cell = ws_vals.cell(r, c)
                                if not isinstance(v_cell, MergedCell):
                                    v_cell.value = new_val
                elif dec.action == "SCALE":
                    col_key = f"{ws.title}:{masked_h}"
                    gid = col_groups.get(c, f"{ws.title}_G0")
                    default_f = _resolve_group_factor(gid)
                    factor = vault.get_or_create_scale(col_key, default_f, group_id=gid)
                    col_factors[c] = factor
                    for r in range(hdet.data_start_row, ws.max_row + 1):
                        cell = ws.cell(r, c)
                        if isinstance(cell, MergedCell):
                            continue
                        if (
                            isinstance(cell.value, str)
                            and cell.value.strip()
                            and not is_formula(cell.value)
                            and not cell.value.strip().startswith("#")
                        ):
                            warnings.append(f"TYPE_ANOMALY: {ws.title}!R{r}C{c} SCALE 列含非数值文本")
                        new_val = scale_value(cell.value, factor)
                        if new_val != cell.value:
                            cell.value = new_val
                            count += 1
                        if ws_vals is not None:
                            v_cell = ws_vals.cell(r, c)
                            if not isinstance(v_cell, MergedCell):
                                v_cell.value = new_val
                replaced_counts[c] = count

            # Pass 1b: 公式列 (formula_cols) — 迭代解析依赖顺序（如 =A*B 后 =A/B），并保护公式文本不动
            pending_scale_formula_cols: List[int] = []
            for c in sorted(formula_cols):
                dec = dec_by_col.get(c)
                if dec is None:
                    continue
                masked_h = masked_headers[c]
                count = 0
                if dec.action == "TOKENIZE":
                    domain = dec.domain or dec.category
                    prefix = dec.prefix or "ENT"
                    for r in range(hdet.data_start_row, ws.max_row + 1):
                        if r in summary_row_set:
                            continue
                        cell = ws.cell(r, c)
                        if isinstance(cell, MergedCell) or is_formula(cell.value):
                            continue
                        if cell.value is not None and str(cell.value).strip() != "":
                            new_val = tokenizer.tokenize(domain, cell.value, prefix)
                            if new_val != cell.value:
                                cell.value = new_val
                                count += 1
                            if ws_vals is not None:
                                v_cell = ws_vals.cell(r, c)
                                if not isinstance(v_cell, MergedCell):
                                    v_cell.value = new_val
                    replaced_counts[c] = count
                elif dec.action == "SCALE":
                    pending_scale_formula_cols.append(c)
                else:
                    replaced_counts[c] = count

            # 迭代推断公式缩放列的有效因子（避免 =A/B 先于 =A*B 执行导致拿不到上游因子）
            remaining = list(pending_scale_formula_cols)
            while remaining:
                progressed = False
                next_remaining: List[int] = []
                for c in remaining:
                    inferred = _infer_formula_col_factor(ws, c, hdet.data_start_row, col_factors)
                    if inferred is not None:
                        col_key = f"{ws.title}:{masked_headers[c]}"
                        gid = col_groups.get(c, f"{ws.title}_G0")
                        existing_row = vault.conn.execute(
                            "SELECT scale_factor, group_id FROM numeric_scale WHERE column_key = ?",
                            (col_key,),
                        ).fetchone()
                        if existing_row is not None:
                            old_factor = float(existing_row[0])
                            if abs(old_factor - inferred) > 1e-6:
                                vault.conn.execute(
                                    "UPDATE numeric_scale SET scale_factor = ?, group_id = ? WHERE column_key = ?",
                                    (float(inferred), gid, col_key),
                                )
                                warnings.append(
                                    f"UPDATED_FORMULA_SCALE_FACTOR: {col_key} 旧因子 {old_factor} 与公式推导因子 {inferred} 不一致，已更新"
                                )
                            elif existing_row[1] is None:
                                vault.conn.execute(
                                    "UPDATE numeric_scale SET group_id = ? WHERE column_key = ?",
                                    (gid, col_key),
                                )
                            factor = float(inferred)
                        else:
                            factor = vault.get_or_create_scale(col_key, inferred, group_id=gid)
                        col_factors[c] = factor
                        progressed = True
                    else:
                        next_remaining.append(c)
                if not progressed:
                    # 优先为含字面量/非派生 (=A*B, =A/B) 的列分配基础组因子，再继续迭代解析下游派生公式列
                    seed_col = None
                    for c in next_remaining:
                        has_derived_only = False
                        has_literal = False
                        for r in range(hdet.data_start_row, ws.max_row + 1):
                            v = ws.cell(r, c).value
                            if isinstance(v, (int, float)) and not isinstance(v, bool):
                                has_literal = True
                                break
                            if is_formula(v) and (_SIMPLE_MUL_RE.match(str(v)) or _SIMPLE_DIV_RE.match(str(v))):
                                has_derived_only = True
                        if has_literal or not has_derived_only:
                            seed_col = c
                            break
                    if seed_col is None:
                        seed_col = next_remaining[0]
                    col_key = f"{ws.title}:{masked_headers[seed_col]}"
                    gid = col_groups.get(seed_col, f"{ws.title}_G0")
                    default_f = _resolve_group_factor(gid)
                    col_factors[seed_col] = vault.get_or_create_scale(col_key, default_f, group_id=gid)
                    remaining = [c for c in next_remaining if c != seed_col]
                    continue
                remaining = next_remaining

            for c in pending_scale_formula_cols:
                factor = col_factors[c]
                count = 0
                for r in range(hdet.data_start_row, ws.max_row + 1):
                    cell = ws.cell(r, c)
                    if isinstance(cell, MergedCell) or is_formula(cell.value):
                        continue
                    new_val = scale_value(cell.value, factor)
                    if new_val != cell.value:
                        cell.value = new_val
                        count += 1
                    if ws_vals is not None:
                        v_cell = ws_vals.cell(r, c)
                        if not isinstance(v_cell, MergedCell):
                            v_cell.value = new_val
                replaced_counts[c] = count

            # Pass 1c: 值视图公式列显式路由（子阶段 1: MUL 及非 DIV/SUM；子阶段 2: DIV；子阶段 3: SUM，保证勾稽一致）
            if ws_vals is not None:
                eval_rows = sorted(set(leading_summary_rows) | set(range(hdet.data_start_row, ws.max_row + 1)))
                deferred_div_cells: List[Tuple[int, int, str]] = []
                deferred_sum_cells: List[Tuple[int, int, str]] = []
                deferred_if_cells: List[Tuple[int, int, str]] = []
                for c in sorted(formula_cols | set(col_groups.keys())):
                    dec = dec_by_col.get(c)
                    if dec is None:
                        continue
                    eff_factor = col_factors.get(c)
                    for r in eval_rows:
                        cell = ws.cell(r, c)
                        if isinstance(cell, MergedCell) or not is_formula(cell.value):
                            continue
                        formula_str = str(cell.value)
                        v_cell = ws_vals.cell(r, c)
                        if isinstance(v_cell, MergedCell):
                            continue

                        if _SIMPLE_SUM_RE.match(formula_str):
                            deferred_sum_cells.append((r, c, formula_str))
                            continue
                        if _SIMPLE_DIV_RE.match(formula_str) or _COMPOSITE_RATIO_RE.match(formula_str):
                            deferred_div_cells.append((r, c, formula_str))
                            continue
                        if _IF_OR_ROUND_RE.match(formula_str):
                            deferred_if_cells.append((r, c, formula_str))
                            continue

                        if dec.action == "SCALE":
                            ok, computed = _eval_simple_mul(formula_str, ws_vals)
                            if not ok:
                                ok, computed = _eval_add_sub_expr(formula_str[1:], ws_vals)
                            if ok:
                                v_cell.value = computed
                            elif v_cell.value is None:
                                unresolved_formula_cells.append((ws.title, r, c, formula_str))
                            else:
                                fallback_f = eff_factor if eff_factor is not None else _resolve_group_factor(col_groups.get(c, f"{ws.title}_G0"))
                                v_cell.value = scale_value(v_cell.value, fallback_f)
                        elif dec.action == "TOKENIZE":
                            domain = dec.domain or dec.category
                            prefix = dec.prefix or "ENT"
                            if v_cell.value is not None and str(v_cell.value).strip() != "":
                                v_cell.value = tokenizer.tokenize(domain, v_cell.value, prefix)
                            elif v_cell.value is None:
                                unresolved_formula_cells.append((ws.title, r, c, formula_str))
                        else:
                            ok_mul, computed_mul = _eval_simple_mul(formula_str, ws_vals)
                            if ok_mul:
                                v_cell.value = computed_mul
                            else:
                                ok_cat, computed_cat = _eval_simple_concat(formula_str, ws_vals)
                                if ok_cat:
                                    v_cell.value = computed_cat
                                    recomputed_concat_cells.add((ws.title, r, c))
                                elif v_cell.value is None:
                                    unresolved_formula_cells.append((ws.title, r, c, formula_str))
                                elif dec.action == "FREE_TEXT" and isinstance(v_cell.value, str) and v_cell.value.strip():
                                    res_v = scrubber.scrub(v_cell.value)
                                    if res_v.total_hits > 0:
                                        free_text_hits += res_v.total_hits
                                    if re.search(r"[\u4e00-\u9fff]", res_v.text):
                                        # 复杂无求值 FREE_TEXT 公式缓存仍含中文明文：阻断外泄并告警
                                        v_cell.value = None
                                        unresolved_formula_cells.append((ws.title, r, c, formula_str))
                                    else:
                                        v_cell.value = res_v.text

                # 子阶段 2: 简单除法公式 =A/B（依赖已重算 MUL 与已缩放字面量，防止派生单价被二次缩放）
                retry_div_cells: List[Tuple[int, int, str]] = []
                for r, c, formula_str in deferred_div_cells:
                    v_cell = ws_vals.cell(r, c)
                    dec = dec_by_col.get(c)
                    eff_factor = col_factors.get(c)
                    ok, computed = _eval_simple_div(formula_str, ws_vals)
                    if ok:
                        v_cell.value = computed
                    else:
                        retry_div_cells.append((r, c, formula_str))

                # 子阶段 3: 求和公式（依赖已缩放字面量与已重算 MUL/DIV 单元格）
                for r, c, formula_str in deferred_sum_cells:
                    v_cell = ws_vals.cell(r, c)
                    dec = dec_by_col.get(c)
                    eff_factor = col_factors.get(c)
                    ok, computed = _eval_simple_sum(formula_str, ws_vals)
                    if ok:
                        v_cell.value = computed
                    elif v_cell.value is None:
                        unresolved_formula_cells.append((ws.title, r, c, formula_str))
                    elif dec is not None and dec.action == "SCALE":
                        fallback_f = eff_factor if eff_factor is not None else _resolve_group_factor(col_groups.get(c, f"{ws.title}_G0"))
                        v_cell.value = scale_value(v_cell.value, fallback_f)

                # 子阶段 3b: 回填依赖 SUM 汇总格的除法公式（如顶部/底部总计行的 =总金额/总数量）
                for r, c, formula_str in retry_div_cells:
                    v_cell = ws_vals.cell(r, c)
                    dec = dec_by_col.get(c)
                    eff_factor = col_factors.get(c)
                    ok, computed = _eval_simple_div(formula_str, ws_vals)
                    if ok:
                        v_cell.value = computed
                    elif v_cell.value is None:
                        unresolved_formula_cells.append((ws.title, r, c, formula_str))
                    elif dec is not None and dec.action == "SCALE":
                        fallback_f = eff_factor if eff_factor is not None else _resolve_group_factor(col_groups.get(c, f"{ws.title}_G0"))
                        v_cell.value = scale_value(v_cell.value, fallback_f)

                # 子阶段 3c: 求值 IF / ROUND / 简单跨表引用公式（依赖已重算的 SUM/DIV/跨表脱敏值）
                for r, c, formula_str in deferred_if_cells:
                    v_cell = ws_vals.cell(r, c)
                    dec = dec_by_col.get(c)
                    eff_factor = col_factors.get(c)
                    if "!" in formula_str:
                        # 延后至 Pass 2 全部工作表完成自由文本/NOTE 脱敏后再统一求值，防止跨表引用抓到脱敏前明文
                        deferred_cross_sheet_if_cells.append(
                            (ws, ws_vals, ws.title, r, c, formula_str, dec, eff_factor, col_groups)
                        )
                        continue
                    ok, computed = _eval_if_round_formula(formula_str, ws_vals, wb_vals=wb_vals)
                    if ok:
                        v_cell.value = computed
                        if isinstance(computed, str):
                            recomputed_concat_cells.add((ws.title, r, c))
                    elif v_cell.value is None:
                        unresolved_formula_cells.append((ws.title, r, c, formula_str))
                    elif dec is not None and dec.action == "SCALE":
                        fallback_f = eff_factor if eff_factor is not None else _resolve_group_factor(col_groups.get(c, f"{ws.title}_G0"))
                        v_cell.value = scale_value(v_cell.value, fallback_f)
                    elif dec is not None and dec.action == "FREE_TEXT" and isinstance(v_cell.value, str) and v_cell.value.strip():
                        res_v = scrubber.scrub(v_cell.value)
                        if res_v.total_hits > 0:
                            free_text_hits += res_v.total_hits
                        if re.search(r"[\u4e00-\u9fff]", res_v.text):
                            # 复杂无求值 FREE_TEXT IF/ROUND 公式缓存仍含中文明文：阻断外泄并告警
                            v_cell.value = None
                            unresolved_formula_cells.append((ws.title, r, c, formula_str))
                        else:
                            v_cell.value = res_v.text

            per_sheet_plans.append((ws, hdet, decisions, masked_headers, replaced_counts, formula_cols, summary_row_set))

        # Pass 2: 收集全局已知实体（仅用于 FREE_TEXT 兜底正则扫描；显式跳过公式格，值视图禁止误 NOTE 化）
        for ws, hdet, decisions, masked_headers, replaced_counts, formula_cols, summary_row_set in per_sheet_plans:
            ws_vals = wb_vals[ws.title] if wb_vals is not None else None
            for dec in decisions:
                if dec.action in ("KEEP", "FLAG"):
                    # Pass 2b: 对保留/标志列中的残留文本执行轻量正则兜底，防止毒丸敏感串泄露
                    c = dec.col_index
                    if c in formula_cols:
                        continue
                    fb_count = 0
                    for r in range(hdet.data_start_row, ws.max_row + 1):
                        if r in summary_row_set:
                            continue
                        cell = ws.cell(r, c)
                        if isinstance(cell, MergedCell) or not isinstance(cell.value, str):
                            continue
                        if not cell.value.strip() or is_formula(cell.value):
                            continue
                        res_fb = scrubber.scrub(cell.value)
                        if res_fb.total_hits > 0:
                            cell.value = res_fb.text
                            regex_fallback_hits += res_fb.total_hits
                            free_text_hits += res_fb.total_hits
                            fb_count += 1
                            if ws_vals is not None:
                                v_cell = ws_vals.cell(r, c)
                                if not isinstance(v_cell, MergedCell):
                                    v_cell.value = res_fb.text
                    if fb_count:
                        replaced_counts[c] = replaced_counts.get(c, 0) + fb_count
                    continue
                if dec.action != "FREE_TEXT":
                    continue
                c = dec.col_index
                count = 0
                is_formula_col = c in formula_cols
                for r in range(hdet.data_start_row, ws.max_row + 1):
                    cell = ws.cell(r, c)
                    if isinstance(cell, MergedCell) or not isinstance(cell.value, str):
                        continue
                    if not cell.value.strip():
                        continue
                    if is_formula(cell.value):
                        # 公式版保持公式不动；值视图中已由脱敏操作数重算的 concat 公式不再二次修改
                        if ws_vals is not None and (ws.title, r, c) not in recomputed_concat_cells:
                            v_cell = ws_vals.cell(r, c)
                            if not isinstance(v_cell, MergedCell) and isinstance(v_cell.value, str) and v_cell.value.strip():
                                res_v = scrubber.scrub(v_cell.value)
                                if res_v.total_hits > 0:
                                    free_text_hits += res_v.total_hits
                                    count += 1
                                if re.search(r"[\u4e00-\u9fff]", res_v.text):
                                    v_cell.value = None
                                else:
                                    v_cell.value = res_v.text
                        continue
                    res = scrubber.scrub(cell.value)
                    if res.total_hits > 0:
                        cell.value = res.text
                        free_text_hits += res.total_hits
                        count += 1
                    elif not is_formula_col and re.search(r"[\u4e00-\u9fff]", cell.value):
                        # 未识别非公式列中仍含中文的自由文本（如无表头合并备注列），整格令牌化为 NOTE_XXX
                        cell.value = tokenizer.tokenize("NOTE", cell.value, "NOTE")
                        count += 1
                    if ws_vals is not None:
                        v_cell = ws_vals.cell(r, c)
                        if not isinstance(v_cell, MergedCell):
                            v_cell.value = cell.value
                replaced_counts[c] = replaced_counts.get(c, 0) + count

            # 提取去实体化列级公式骨架（供 howtoread_llm.md 输出关系拓扑与抽象语义角色）
            sheet_skeletons = _extract_formula_skeletons(ws, formula_cols, hdet.data_start_row, masked_headers)
            formula_skeletons_by_sheet[ws.title] = sheet_skeletons
            sum_refs: set[int] = set()
            for skel_str in sheet_skeletons.values():
                if "SUM(" in skel_str.upper() or "+" in skel_str:
                    for m_col in re.finditer(r"COL_(\d+)", skel_str):
                        sum_refs.add(int(m_col.group(1)))
            sum_ref_cols_by_sheet[ws.title] = sum_refs

            # Pass 3: 表头脱敏写入（仅写入已识别的非空列头，保留标准通用财务表头，不碰汇总行/合并副格）
            for c, masked_h in masked_headers.items():
                for hr in hdet.header_rows:
                    h_cell = ws.cell(hr, c)
                    if not isinstance(h_cell, MergedCell) and not is_formula(h_cell.value):
                        if h_cell.value is not None and str(h_cell.value).strip() != "":
                            if not _is_generic_financial_header(h_cell.value):
                                h_cell.value = masked_h
                    if ws_vals is not None:
                        vh_cell = ws_vals.cell(hr, c)
                        if not isinstance(vh_cell, MergedCell):
                            if vh_cell.value is not None and str(vh_cell.value).strip() != "":
                                if not _is_generic_financial_header(vh_cell.value):
                                    vh_cell.value = masked_h

            # 高敏防指纹模式：对 RATE_RATIO 列执行比率轻度舍入（消除 15 位小数跨表指纹）
            if round_ratios is not None:
                for dec in decisions:
                    if dec.category != "RATE_RATIO":
                        continue
                    rc = dec.col_index
                    for r in range(hdet.data_start_row, ws.max_row + 1):
                        if ws_vals is not None:
                            vc = ws_vals.cell(r, rc)
                            if not isinstance(vc, MergedCell) and isinstance(vc.value, (int, float)) and not isinstance(vc.value, bool):
                                vc.value = round(float(vc.value), round_ratios)
                        cc = ws.cell(r, rc)
                        if not isinstance(cc, MergedCell) and not is_formula(cc.value) and isinstance(cc.value, (int, float)) and not isinstance(cc.value, bool):
                            cc.value = round(float(cc.value), round_ratios)

            # STEP_3: 仅在 LLM 值视图执行结构净化（错误值 -> NO_DATA、补齐空表头 COL_XX、裁剪尾随全空行列）
            if ws_vals is not None:
                _cleanup_values_view_sheet(ws_vals, hdet.header_rows, placeholder=ERROR_PLACEHOLDER)

            for dec in decisions:
                if dec.action == "SKIP_EMPTY":
                    continue
                audit_records.append((ws.title, dec, masked_headers[dec.col_index], replaced_counts.get(dec.col_index, 0), dec.col_index in formula_cols))

        # Pass 2c: 统一求值跨表 IF/ROUND 公式（此时全部工作表的 TOKENIZE 与 FREE_TEXT/NOTE 脱敏均已完成）
        for _ws_c, ws_vals_c, s_title_c, r_c, c_c, formula_str_c, dec_c, eff_factor_c, col_groups_c in deferred_cross_sheet_if_cells:
            v_cell_c = ws_vals_c.cell(r_c, c_c)
            if isinstance(v_cell_c, MergedCell):
                continue
            ok_c, computed_c = _eval_if_round_formula(formula_str_c, ws_vals_c, wb_vals=wb_vals)
            if ok_c:
                v_cell_c.value = computed_c
                if isinstance(computed_c, str):
                    recomputed_concat_cells.add((s_title_c, r_c, c_c))
            elif v_cell_c.value is None:
                unresolved_formula_cells.append((s_title_c, r_c, c_c, formula_str_c))
            elif dec_c is not None and dec_c.action == "SCALE":
                fallback_f_c = eff_factor_c if eff_factor_c is not None else _resolve_group_factor(col_groups_c.get(c_c, f"{s_title_c}_G0"))
                v_cell_c.value = scale_value(v_cell_c.value, fallback_f_c)
            elif dec_c is not None and dec_c.action == "FREE_TEXT" and isinstance(v_cell_c.value, str) and v_cell_c.value.strip():
                res_vc = scrubber.scrub(v_cell_c.value)
                if res_vc.total_hits > 0:
                    free_text_hits += res_vc.total_hits
                if re.search(r"[\u4e00-\u9fff]", res_vc.text):
                    v_cell_c.value = None
                    unresolved_formula_cells.append((s_title_c, r_c, c_c, formula_str_c))
                else:
                    v_cell_c.value = res_vc.text

        # Pass 4: 对供应商/客户域执行高相似实体模糊警示扫描（只警示、不自动合并）
        sup_entities = [
            row[0]
            for row in vault.conn.execute(
                "SELECT raw_value FROM token_map WHERE domain = 'ORG_SUP'"
            ).fetchall()
        ]
        fuzzy_alerts: List[FuzzyAlert] = find_similar_entities("ORG_SUP", sup_entities, threshold=88.0)

        # STEP_4: 动态枚举已发放 Token 前缀与缩放组标签（仅反向泄密闸门在内存校验 raw_value / k）
        emitted_prefixes = _collect_emitted_token_prefixes(vault)
        scale_group_labels = _load_scale_group_labels(vault)
        guide_guard_raw_values = [
            row[0]
            for row in vault.conn.execute(
                "SELECT raw_value FROM token_map WHERE domain != '__HEADER__'"
            ).fetchall()
        ]
        guide_guard_scale_factors = [
            float(row[0])
            for row in vault.conn.execute("SELECT scale_factor FROM numeric_scale").fetchall()
        ]

        wb.save(str(output_path))
        if wb_vals is not None:
            wb_vals.save(str(values_view_path))

        if unresolved_formula_cells:
            warnings.append(
                f"UNRESOLVED_FORMULA_CACHE: {len(unresolved_formula_cells)} 个公式单元格缺少缓存值且无法离线求值"
            )

        # 生成按 sheet 分节的审计报告（不含明文实体，仅统计与警示数量/代号）
        audit_lines = [
            f"# 脱敏审计报告：{input_path.name}",
            "",
            f"- 输入文件：`{input_path.name}`",
            f"- 输出文件（保留公式）：`{output_path.name}`",
            f"- LLM 值视图（无公式文本）：`{values_view_path.name if export_values_view else '未启用'}`",
            f"- 有效脱敏列数：`{len(audit_records)}`（已跳过纯空列）",
            f"- 自由文本正则命中总数：`{free_text_hits}`",
            f"- 疑似笔误/重复实体警示数（`ORG_SUP`）：`{len(fuzzy_alerts)}`",
            f"- 未解析无缓存公式格数：`{len(unresolved_formula_cells)}`",
            "",
            "## 各工作表处理明细",
            "",
        ]
        current_sheet = None
        for s_title, dec, masked_h, cnt, has_f in audit_records:
            if s_title != current_sheet:
                current_sheet = s_title
                h_rows, d_start, h_reason = sheet_meta[s_title]
                audit_lines.extend([
                    f"### Sheet: `{s_title}`（表头行 `{h_rows}`，数据起始行 `{d_start}` — {h_reason}）",
                    "",
                    "| 列序号 | 脱敏表头 | 实体域 | 判定类目 | 执行策略 | 含公式 | 替换/处理条数 | 判定依据 |",
                    "| :---: | :--- | :--- | :--- | :--- | :---: | :---: | :--- |",
                ])
            audit_lines.append(
                f"| {dec.col_index} | {masked_h} | {dec.domain or '-'} | {dec.category} | {dec.action} | {'是' if has_f else '否'} | {cnt} | {dec.reason} |"
            )
        audit_lines.append("")

        if fuzzy_alerts:
            audit_lines.extend([
                "## 疑似笔误/重复实体警示（仅本地提示，不自动合并）",
                "",
                f"共检测到 **{len(fuzzy_alerts)}** 对核心字号相似度 ≥ 88 的供应商名称（具体对照请查本地 `vault.db`）。",
                "",
            ])

        audit_path.write_text("\n".join(audit_lines), encoding="utf-8")

        # 生成本地留底版 howtoread_local.md（分 sheet）
        local_lines = [
            f"# 本地数据阅读指引（howtoread_local.md）：{output_path.name}",
            "",
            "> **安全提示**：本文件含原始表头中文名，仅限本地留底，请勿直接上传给公共大模型。上传时请使用 `howtoread_llm.md`。",
            "",
        ]
        current_sheet = None
        for s_title, dec, masked_h, _, has_f in audit_records:
            if s_title != current_sheet:
                current_sheet = s_title
                local_lines.extend([
                    f"## Sheet: `{s_title}`",
                    "",
                    "| 脱敏列代号 | 原始表头含义（本地留底） | 实体域 | 数据类目 | 处理方式 | 含公式 |",
                    "| :--- | :--- | :--- | :--- | :--- | :---: |",
                ])
            raw_h = dec.header if len(dec.header) <= 35 else dec.header[:32] + "..."
            local_lines.append(f"| `{masked_h}` | {raw_h} | {dec.domain or '-'} | {dec.category} | {dec.action} | {'是' if has_f else '否'} |")
        howtoread_path.write_text("\n".join(local_lines) + "\n", encoding="utf-8")

        # 生成 LLM 安全版 howtoread_llm.md（结构化指导 Prompt + 去敏公式骨架 + 抽象语义角色 + 反向泄密闸门）
        llm_guide_path = output_path.parent / "howtoread_llm.md"
        if emitted_prefixes:
            prefix_desc = "、".join(f"`{p}_XXX`" for p in emitted_prefixes)
        else:
            prefix_desc = "（本次未生成实体代号）"
        llm_lines = [
            f"# LLM 数据分析指引：{output_path.name}",
            "",
            "## 0. 执行指令（请先阅读再操作数据）",
            "1. 汇总统计前先跳过表头行与汇总行（详见各 Sheet 结构约定），避免重复计算。",
            f"2. 将 `{ERROR_PLACEHOLDER}` 视为缺失值，**严禁当作 `0` 处理或纳入均值分母**。",
            "3. 计算综合比率/均价时必须使用**加权公式**（`SUM(分子)/SUM(分母)`），**禁止对比率列直接求简单平均**。",
            "4. **缩放组可比性规则**：同一`缩放组`内允许加减、求和、求占比与排序；**严禁将不同缩放组的数值直接相加**。",
            "5. 新建汇总/分析表时，仅在**同一缩放组**内可安全套用基础 Excel 公式（如 `SUM`、`AVERAGE`、`IF`），避免写死静态结果。",
            "6. 输出分析报告或结果表格时，**原样保留所有 Token**（不改大小写、不增删下划线、不拆分复合键），严禁猜测或编造真实名称。",
            "7. 输出最终结论前请自检：是否排除了汇总行？是否误跨缩放组相加？是否保留了全部 Token？",
            "",
            "## 1. 推荐读取文件与安全边界",
            f"- **强烈推荐读取值视图**：`{values_view_path.name}`（已用缓存值替代公式、无外部链接、无空公式列、尾随全空行列已裁剪，适合 `pandas` / 大模型直接分析）。"
            if export_values_view else
            f"- 当前仅导出公式版：`{output_path.name}`（公式列在 `data_only=True` 下可能为空）。",
            f"- 本次出现的全部实体代号前缀：{prefix_desc}。所有代号均为**全簿唯一确定性映射**（同代号 = 同一实体，可跨表关联）。",
            "- 不同工作表的 `COL_XX` 作用域相互独立，请务必结合 Sheet 名引用。",
            *(
                ["- **源 `.xls` 同表同组缩放提示**：因源 `.xls` 文件不含公式依赖信息，同表所有 `SCALE` 列已默认归入同一缩放组（`*_XLS_G1`），以保留表内加减勾稽。"]
                if xls_convert_meta is not None else []
            ),
            *(
                [f"- **防指纹提示**：所有比率列（`RATE_RATIO`）已轻度舍入至 `{round_ratios}` 位小数，轻微尾差属正常现象。"]
                if round_ratios is not None else []
            ),
            "",
        ]
        current_sheet = None
        for s_title, dec, masked_h, _, has_f in audit_records:
            if s_title != current_sheet:
                current_sheet = s_title
                h_rows, d_start, _ = sheet_meta[s_title]
                s_rows = summary_rows_by_sheet.get(s_title, [])
                sum_note = f"；汇总行：`{s_rows}`（统计明细时请跳过）" if s_rows else ""
                skip_note = f"表头占第 `{h_rows}` 行，数据从第 `{d_start}` 行开始{sum_note}"
                llm_lines.extend([
                    f"## Sheet: `{s_title}`",
                    f"> 结构约定：{skip_note}。",
                    "",
                ])
                s_skels = formula_skeletons_by_sheet.get(s_title, {})
                if s_skels:
                    llm_lines.append("### 列级关系拓扑（已去敏）")
                    for col_i in sorted(s_skels.keys()):
                        llm_lines.append(f"- `COL_{col_i:02d}` = `{s_skels[col_i]}`")
                    llm_lines.append("")
                if include_column_meaning:
                    llm_lines.extend([
                        "| 列代号 | 通用列义 | 语义角色 | 缩放组 | 推荐操作 | 禁止操作 |",
                        "| :--- | :--- | :--- | :--- | :--- | :--- |",
                    ])
                else:
                    llm_lines.extend([
                        "| 列代号 | 语义角色 | 数据类目 | 缩放组 | 含公式 | 推荐操作 | 禁止操作 |",
                        "| :--- | :--- | :--- | :--- | :---: | :--- | :--- |",
                    ])
            skel_text = formula_skeletons_by_sheet.get(s_title, {}).get(dec.col_index, "")
            ref_in_sum = dec.col_index in sum_ref_cols_by_sheet.get(s_title, set())
            role, forbid = _infer_semantic_role(dec, skel_text, ref_in_sum)
            if dec.category == "FLAG":
                op = "枚举频数统计/占比"
            elif dec.domain == "NOTE":
                op = "仅按 Token 分组计数"
            elif dec.action == "TOKENIZE":
                op = "分组、计数、去重、跨表关联"
            elif dec.action == "SCALE":
                op = "同组内比较大小、算占比、同比/环比"
            elif dec.action == "KEEP":
                op = "排序、对比、区间分析"
            else:
                op = "按 NOTE 分组计数"
            if has_f:
                op += "（公式列读值视图）"
            group_label = scale_group_labels.get(f"{s_title}:{masked_h}", "-") if dec.action == "SCALE" else ("INVARIANT" if dec.category == "RATE_RATIO" else "-")
            if include_column_meaning:
                raw_h = dec.header if len(dec.header) <= 30 else dec.header[:27] + "..."
                llm_lines.append(f"| `{masked_h}` | {raw_h} | {role} | `{group_label}` | {op} | {forbid} |")
            else:
                llm_lines.append(f"| `{masked_h}` | {role} | {dec.category} | `{group_label}` | {'是' if has_f else '否'} | {op} | {forbid} |")
        llm_lines.extend([
            "",
            "## 2. 输出契约（重要）",
            "- 在输出的分析报告或结果表格中，请**原样保留所有 Token**（如 `DRUG_001`、`SUP_002`、`COL_05`）。",
            "- **不要修改大小写、不要增删下划线、不要拆分复合键**，以便本地工具一键精准还原。",
            "",
        ])
        llm_guide_text = "\n".join(llm_lines)
        # 反向泄密闸门：非 include_column_meaning 模式下确保零 raw_value 与零具体 k 泄露
        if not include_column_meaning:
            llm_guide_text, leak_hits = scrub_guide_leaks(
                llm_guide_text,
                raw_values=guide_guard_raw_values,
                scale_factors=guide_guard_scale_factors,
            )
            if leak_hits:
                warnings.append(f"GUIDE_LEAK_REDACTED: howtoread_llm.md 自动拦截并脱敏 {leak_hits} 处疑似敏感词/缩放系数")
        else:
            llm_guide_text, leak_hits = scrub_guide_leaks(
                llm_guide_text,
                raw_values=[],
                scale_factors=guide_guard_scale_factors,
            )
            if leak_hits:
                warnings.append(f"GUIDE_LEAK_REDACTED: howtoread_llm.md 自动拦截并脱敏 {leak_hits} 处疑似缩放系数")
        llm_guide_path.write_text(llm_guide_text, encoding="utf-8")

        # #4 导出前 3 行自动体检红黄灯（纯函数返回结构化结果，供 CLI 与后续 GUI 共同复用）
        health_items = run_export_health_check(
            values_view_path=values_view_path if export_values_view else None,
            summary_rows_by_sheet=summary_rows_by_sheet,
            scale_groups=scale_group_labels,
            unresolved_formula_count=len(unresolved_formula_cells),
            warnings=warnings,
            values_view_workbook=wb_vals if export_values_view else None,
        )

        result = {
            "output_path": str(output_path),
            "values_view_path": str(values_view_path) if export_values_view else None,
            "audit_path": str(audit_path),
            "howtoread_path": str(howtoread_path),
            "howtoread_llm_path": str(llm_guide_path),
            "free_text_hits": free_text_hits,
            "regex_fallback_hits": regex_fallback_hits,
            "fuzzy_alerts": len(fuzzy_alerts),
            "columns": len(audit_records),
            "formula_columns": formula_columns_by_sheet,
            "normalized_headers": normalized_headers_by_sheet,
            "summary_rows": summary_rows_by_sheet,
            "unresolved_formula_count": len(unresolved_formula_cells),
            "warnings": warnings,
            "health_checks": [item.to_dict() for item in health_items],
        }
        vault.commit_batch()
        return result
