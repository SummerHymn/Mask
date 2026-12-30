"""公式列识别、安全离线求值与缩放分组（自 core.pipeline 拆出的无状态辅助；第一刀只搬位置，行为逐字不变）。"""

from __future__ import annotations

import re
from typing import Dict, List, Optional, Tuple

from openpyxl.utils import column_index_from_string

from core.numeric import is_formula


_CELL_REF_RE = re.compile(r"^\$?([A-Za-z]+)\$?(\d+)$")
_SIMPLE_MUL_RE = re.compile(r"^=\s*\$?([A-Za-z]+)\$?(\d+)\s*\*\s*\$?([A-Za-z]+)\$?(\d+)\s*$")
_SIMPLE_DIV_RE = re.compile(r"^=\s*\$?([A-Za-z]+)\$?(\d+)\s*/\s*\$?([A-Za-z]+)\$?(\d+)\s*$")
_SIMPLE_SUM_RE = re.compile(
    r"^=\s*SUM\(\s*\$?([A-Za-z]+)\$?(\d+)\s*:\s*\$?([A-Za-z]+)\$?(\d+)\s*\)\s*$",
    re.IGNORECASE,
)
_QUOTED_STR_RE = re.compile(r'"(?:""|[^"])*"')
_RANGE_REF_RE = re.compile(r"\$?([A-Za-z]+)\$?(\d+)\s*:\s*\$?([A-Za-z]+)\$?(\d+)")
_SINGLE_CELL_REF_RE = re.compile(r"(?<![A-Za-z0-9_!])\$?([A-Za-z]+)\$?(\d+)(?![A-Za-z0-9_])")
_COMPOSITE_RATIO_RE = re.compile(
    r"^=\s*(?:\(\s*([^()]+)\s*\)|SUM\(\s*\$?([A-Za-z]+)\$?(\d+)\s*:\s*\$?([A-Za-z]+)\$?(\d+)\s*\))\s*/\s*\$?([A-Za-z]+)\$?(\d+)\s*$",
    re.IGNORECASE,
)
_CROSS_SHEET_CELL_RE = re.compile(
    r"^(?:'([^']+)'|([^'!]+))!\$?([A-Za-z]+)\$?(\d+)$"
)
_IF_OR_ROUND_RE = re.compile(r"^=\s*(?:IF|ROUND)\s*\(", re.IGNORECASE)


def _eval_simple_concat(formula: str, ws_vals) -> Tuple[bool, object]:
    """安全离线求值单表简单 & 字符串拼接公式（使用已脱敏的值视图操作数）。"""
    if not formula.startswith("=") or "&" not in formula:
        return False, None
    expr = formula[1:]
    parts: List[str] = []
    buf: List[str] = []
    in_quote = False
    i = 0
    while i < len(expr):
        ch = expr[i]
        if ch == '"':
            buf.append(ch)
            if in_quote and i + 1 < len(expr) and expr[i + 1] == '"':
                buf.append('"')
                i += 1
            else:
                in_quote = not in_quote
        elif ch == "&" and not in_quote:
            parts.append("".join(buf).strip())
            buf = []
        else:
            buf.append(ch)
        i += 1
    if in_quote:
        return False, None
    parts.append("".join(buf).strip())
    if len(parts) < 2:
        return False, None

    out_chunks: List[str] = []
    for p in parts:
        if not p:
            return False, None
        if len(p) >= 2 and p[0] == '"' and p[-1] == '"':
            out_chunks.append(p[1:-1].replace('""', '"'))
            continue
        m = _CELL_REF_RE.match(p)
        if not m:
            return False, None
        col = column_index_from_string(m.group(1))
        row = int(m.group(2))
        val = ws_vals.cell(row, col).value
        out_chunks.append("" if val is None else str(val))
    return True, "".join(out_chunks)


def _eval_simple_mul(formula: str, ws_vals) -> Tuple[bool, object]:
    m = _SIMPLE_MUL_RE.match(formula)
    if not m:
        return False, None
    c1, r1, c2, r2 = (
        column_index_from_string(m.group(1)),
        int(m.group(2)),
        column_index_from_string(m.group(3)),
        int(m.group(4)),
    )
    v1 = ws_vals.cell(r1, c1).value
    v2 = ws_vals.cell(r2, c2).value
    if (
        isinstance(v1, (int, float))
        and not isinstance(v1, bool)
        and isinstance(v2, (int, float))
        and not isinstance(v2, bool)
    ):
        return True, round(v1 * v2, 6)
    return False, None


def _eval_add_sub_expr(expr: str, ws_vals) -> Tuple[bool, Optional[float]]:
    """安全求值纯单元格 +/- 算术表达式（如 D2+E2+F2 或 D2-E2）。"""
    clean = expr.strip()
    if not clean or any(ch not in "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789$+- " for ch in clean):
        return False, None
    if "+" not in clean and "-" not in clean:
        return False, None
    tokens = re.findall(r"[+-]?|\$?[A-Za-z]+\$?\d+", clean)
    total = 0.0
    sign = 1.0
    found = False
    for tok in tokens:
        t = tok.strip()
        if not t:
            continue
        if t == "+":
            sign = 1.0
            continue
        if t == "-":
            sign = -1.0
            continue
        mr = _CELL_REF_RE.match(t)
        if not mr:
            return False, None
        vv = ws_vals.cell(int(mr.group(2)), column_index_from_string(mr.group(1))).value
        if vv is None:
            continue
        if isinstance(vv, bool) or not isinstance(vv, (int, float)):
            return False, None
        total += sign * float(vv)
        found = True
        sign = 1.0
    if not found:
        return False, None
    return True, round(total, 6)


def _eval_simple_div(formula: str, ws_vals) -> Tuple[bool, object]:
    """安全离线求值单表简单 =A/B 或复合 =(A+B)/C、=SUM(A:B)/C 除法公式（除零返回 #DIV/0!）。"""
    m = _SIMPLE_DIV_RE.match(formula)
    if m:
        c1, r1, c2, r2 = (
            column_index_from_string(m.group(1)),
            int(m.group(2)),
            column_index_from_string(m.group(3)),
            int(m.group(4)),
        )
        v1 = ws_vals.cell(r1, c1).value
        v2 = ws_vals.cell(r2, c2).value
        if (
            isinstance(v1, (int, float))
            and not isinstance(v1, bool)
            and isinstance(v2, (int, float))
            and not isinstance(v2, bool)
        ):
            if v2 == 0:
                return True, "#DIV/0!"
            return True, round(v1 / v2, 6)
        return False, None

    mc = _COMPOSITE_RATIO_RE.match(formula)
    if not mc:
        return False, None
    den_col = column_index_from_string(mc.group(6))
    den_row = int(mc.group(7))
    den_val = ws_vals.cell(den_row, den_col).value
    if isinstance(den_val, bool) or not isinstance(den_val, (int, float)):
        return False, None

    if mc.group(2) is not None:
        c1, r1 = column_index_from_string(mc.group(2)), int(mc.group(3))
        c2, r2 = column_index_from_string(mc.group(4)), int(mc.group(5))
        num_val = 0.0
        found = False
        for rr in range(min(r1, r2), max(r1, r2) + 1):
            for cc in range(min(c1, c2), max(c1, c2) + 1):
                vv = ws_vals.cell(rr, cc).value
                if vv is None:
                    continue
                if isinstance(vv, bool) or not isinstance(vv, (int, float)):
                    return False, None
                num_val += float(vv)
                found = True
        if not found:
            return False, None
    else:
        ok_num, num_opt = _eval_add_sub_expr(mc.group(1), ws_vals)
        if not ok_num or num_opt is None:
            return False, None
        num_val = num_opt

    if den_val == 0:
        return True, "#DIV/0!"
    return True, round(num_val / float(den_val), 6)


def _eval_simple_sum(formula: str, ws_vals) -> Tuple[bool, object]:
    m = _SIMPLE_SUM_RE.match(formula)
    if not m:
        return False, None
    c1, r1, c2, r2 = (
        column_index_from_string(m.group(1)),
        int(m.group(2)),
        column_index_from_string(m.group(3)),
        int(m.group(4)),
    )
    total = 0.0
    found_any = False
    for rr in range(min(r1, r2), max(r1, r2) + 1):
        for cc in range(min(c1, c2), max(c1, c2) + 1):
            val = ws_vals.cell(rr, cc).value
            if val is None:
                continue
            if isinstance(val, bool) or not isinstance(val, (int, float)):
                return False, None
            total += float(val)
            found_any = True
    if not found_any:
        return False, None
    return True, round(total, 6)


def _split_top_level_args(arg_str: str) -> Optional[List[str]]:
    """按顶层逗号拆分函数参数（忽略双引号内与嵌套括号内的逗号）。"""
    args: List[str] = []
    buf: List[str] = []
    depth = 0
    in_quote = False
    i = 0
    while i < len(arg_str):
        ch = arg_str[i]
        if ch == '"':
            buf.append(ch)
            if in_quote and i + 1 < len(arg_str) and arg_str[i + 1] == '"':
                buf.append('"')
                i += 1
            else:
                in_quote = not in_quote
        elif not in_quote:
            if ch == "(":
                depth += 1
                buf.append(ch)
            elif ch == ")":
                depth -= 1
                if depth < 0:
                    return None
                buf.append(ch)
            elif ch == "," and depth == 0:
                args.append("".join(buf).strip())
                buf = []
            else:
                buf.append(ch)
        else:
            buf.append(ch)
        i += 1
    if in_quote or depth != 0:
        return None
    args.append("".join(buf).strip())
    return args


def _strip_outer_func(expr: str, func_name: str) -> Optional[str]:
    """若 expr 形如 FUNC(...)（括号匹配到末尾），返回括号内参数字符串。"""
    s = expr.strip()
    prefix = func_name.upper() + "("
    if not s.upper().startswith(prefix) or not s.endswith(")"):
        return None
    depth = 0
    in_quote = False
    i = len(prefix) - 1
    while i < len(s):
        ch = s[i]
        if ch == '"':
            if in_quote and i + 1 < len(s) and s[i + 1] == '"':
                i += 1
            else:
                in_quote = not in_quote
        elif not in_quote:
            if ch == "(":
                depth += 1
            elif ch == ")":
                depth -= 1
                if depth == 0:
                    if i == len(s) - 1:
                        return s[len(prefix) : -1]
                    return None
        i += 1
    return None


def _eval_scalar_expr(expr: str, ws_vals, wb_vals=None) -> Tuple[bool, object]:
    """安全递归求值标量表达式（字面量/单格/跨表 Sheet!Cell/ROUND/嵌套 IF）。禁止使用 eval()。"""
    s = expr.strip()
    if not s:
        return False, None

    # 1) 双引号字符串字面量
    if len(s) >= 2 and s[0] == '"' and s[-1] == '"':
        inner = s[1:-1]
        # 确认首尾引号确实是同一对字符串
        i = 0
        valid = True
        while i < len(inner):
            if inner[i] == '"':
                if i + 1 < len(inner) and inner[i + 1] == '"':
                    i += 2
                    continue
                valid = False
                break
            i += 1
        if valid:
            return True, inner.replace('""', '"')

    # 2) 数字字面量
    if re.match(r"^-?\d+(?:\.\d+)?$", s):
        return True, float(s) if "." in s else int(s)

    # 3) 跨表引用 Sheet!Cell（含中文或带单引号 Sheet 名）
    m_cs = _CROSS_SHEET_CELL_RE.match(s)
    if m_cs:
        sheet_name = (m_cs.group(1) or m_cs.group(2) or "").strip()
        target_wb = wb_vals if wb_vals is not None else getattr(ws_vals, "parent", None)
        if target_wb is None or sheet_name not in target_wb.sheetnames:
            return False, None
        target_ws = target_wb[sheet_name]
        col = column_index_from_string(m_cs.group(3))
        row = int(m_cs.group(4))
        return True, target_ws.cell(row, col).value

    # 4) 单表引用 Cell
    m_cell = _CELL_REF_RE.match(s)
    if m_cell:
        col = column_index_from_string(m_cell.group(1))
        row = int(m_cell.group(2))
        return True, ws_vals.cell(row, col).value

    # 5) ROUND(expr, digits)
    round_inner = _strip_outer_func(s, "ROUND")
    if round_inner is not None:
        args = _split_top_level_args(round_inner)
        if not args or len(args) != 2:
            return False, None
        ok_v, val = _eval_scalar_expr(args[0], ws_vals, wb_vals=wb_vals)
        ok_n, nd = _eval_scalar_expr(args[1], ws_vals, wb_vals=wb_vals)
        if not ok_v or not ok_n:
            return False, None
        if val is None or val == "":
            return False, None
        if isinstance(val, bool) or not isinstance(val, (int, float)):
            return False, None
        if isinstance(nd, bool) or not isinstance(nd, (int, float)):
            return False, None
        return True, round(float(val), int(nd))

    # 6) 嵌套 IF(cond, true_expr, false_expr)
    if_inner = _strip_outer_func(s, "IF")
    if if_inner is not None:
        return _eval_if_args(if_inner, ws_vals, wb_vals=wb_vals)

    # 7) 简单 +/- 算术表达式
    ok_add, add_val = _eval_add_sub_expr(s, ws_vals)
    if ok_add:
        return True, add_val

    return False, None


def _eval_if_args(if_inner: str, ws_vals, wb_vals=None) -> Tuple[bool, object]:
    args = _split_top_level_args(if_inner)
    if not args or len(args) not in (2, 3):
        return False, None
    cond_str = args[0]
    true_expr = args[1]
    false_expr = args[2] if len(args) == 3 else "FALSE"

    # 在顶层拆分比较运算符（忽略引号与括号内）
    op_pos = -1
    op_str = ""
    depth = 0
    in_quote = False
    i = 0
    while i < len(cond_str):
        ch = cond_str[i]
        if ch == '"':
            if in_quote and i + 1 < len(cond_str) and cond_str[i + 1] == '"':
                i += 1
            else:
                in_quote = not in_quote
        elif not in_quote:
            if ch == "(":
                depth += 1
            elif ch == ")":
                depth -= 1
            elif depth == 0:
                two = cond_str[i : i + 2]
                if two in ("<>", "<=", ">="):
                    op_pos = i
                    op_str = two
                    break
                if ch in ("=", "<", ">"):
                    op_pos = i
                    op_str = ch
                    break
        i += 1
    if op_pos < 0:
        return False, None

    lhs_str = cond_str[:op_pos].strip()
    rhs_str = cond_str[op_pos + len(op_str) :].strip()
    ok_l, lhs = _eval_scalar_expr(lhs_str, ws_vals, wb_vals=wb_vals)
    ok_r, rhs = _eval_scalar_expr(rhs_str, ws_vals, wb_vals=wb_vals)
    if not ok_l or not ok_r:
        return False, None

    # Excel 语义：None 与 "" 视作相等
    l_norm = "" if lhs is None else lhs
    r_norm = "" if rhs is None else rhs
    both_num = (
        isinstance(l_norm, (int, float))
        and not isinstance(l_norm, bool)
        and isinstance(r_norm, (int, float))
        and not isinstance(r_norm, bool)
    )
    try:
        if op_str == "=":
            cond_ok = (float(l_norm) == float(r_norm)) if both_num else (l_norm == r_norm)
        elif op_str == "<>":
            cond_ok = (float(l_norm) != float(r_norm)) if both_num else (l_norm != r_norm)
        elif op_str == "<":
            cond_ok = float(l_norm) < float(r_norm) if both_num else str(l_norm) < str(r_norm)
        elif op_str == ">":
            cond_ok = float(l_norm) > float(r_norm) if both_num else str(l_norm) > str(r_norm)
        elif op_str == "<=":
            cond_ok = float(l_norm) <= float(r_norm) if both_num else str(l_norm) <= str(r_norm)
        elif op_str == ">=":
            cond_ok = float(l_norm) >= float(r_norm) if both_num else str(l_norm) >= str(r_norm)
        else:
            return False, None
    except Exception:
        return False, None

    chosen = true_expr if cond_ok else false_expr
    if chosen.upper() == "FALSE":
        return True, False
    if chosen.upper() == "TRUE":
        return True, True
    return _eval_scalar_expr(chosen, ws_vals, wb_vals=wb_vals)


def _eval_if_round_formula(formula: str, ws_vals, wb_vals=None) -> Tuple[bool, object]:
    """安全离线求值 IF / ROUND / 简单跨表引用公式（覆盖嵌套 IF+ROUND 与空串判断）。"""
    if not isinstance(formula, str) or not _IF_OR_ROUND_RE.match(formula):
        return False, None
    return _eval_scalar_expr(formula[1:].strip(), ws_vals, wb_vals=wb_vals)


def _infer_formula_col_factor(
    ws,
    col_idx: int,
    data_start_row: int,
    col_factors: Dict[int, float],
) -> Optional[float]:
    """推断单表简单乘法/除法/求和公式列的有效乘性缩放系数，以保证公式版重算值、值视图与 vault 一致。"""
    mul_factors: List[float] = []
    div_factors: List[float] = []
    sum_factors: List[float] = []
    for r in range(data_start_row, ws.max_row + 1):
        val = ws.cell(r, col_idx).value
        if not is_formula(val):
            continue
        m_mul = _SIMPLE_MUL_RE.match(val)
        if m_mul:
            c1 = column_index_from_string(m_mul.group(1))
            c2 = column_index_from_string(m_mul.group(3))
            if c1 in col_factors and c2 in col_factors:
                mul_factors.append(round(col_factors[c1] * col_factors[c2], 8))
            continue
        m_div = _SIMPLE_DIV_RE.match(val)
        if m_div:
            c1 = column_index_from_string(m_div.group(1))
            c2 = column_index_from_string(m_div.group(3))
            if c1 in col_factors and c2 in col_factors and col_factors[c2] != 0:
                div_factors.append(round(col_factors[c1] / col_factors[c2], 8))
            continue
        m_sum = _SIMPLE_SUM_RE.match(val)
        if m_sum:
            c1 = column_index_from_string(m_sum.group(1))
            c2 = column_index_from_string(m_sum.group(3))
            if c1 == c2 and c1 in col_factors and c1 != col_idx:
                sum_factors.append(col_factors[c1])
    if mul_factors and len(set(mul_factors)) == 1:
        return mul_factors[0]
    if div_factors and len(set(div_factors)) == 1:
        return div_factors[0]
    if sum_factors and len(set(sum_factors)) == 1:
        return sum_factors[0]
    return None


def assign_scale_groups(
    ws,
    scale_cols: List[int],
    formula_cols: set[int],
    data_start_row: int = 2,
    same_sheet_group: bool = False,
) -> Dict[int, str]:
    """单表缩放分组（Union-Find）：将 SUM/+/- 以及复合比率公式（如 =(E+F)/D）涉及的原子列并入同一缩放组。
    当 same_sheet_group=True（如源自 .xls 纯值转换、无公式依赖图）时，同表全部 SCALE 列默认归入同一缩放组。
    """
    if same_sheet_group:
        gid = f"{ws.title}_XLS_G1"
        return {c: gid for c in sorted(scale_cols)}
    scale_set = set(scale_cols)
    parent: Dict[int, int] = {c: c for c in scale_cols}

    def _find(x: int) -> int:
        while parent[x] != x:
            parent[x] = parent[parent[x]]
            x = parent[x]
        return x

    def _union(a: int, b: int) -> None:
        ra, rb = _find(a), _find(b)
        if ra != rb:
            parent[rb] = ra

    for c in sorted(formula_cols):
        for r in range(data_start_row, ws.max_row + 1):
            val = ws.cell(r, c).value
            if not is_formula(val):
                continue
            expr = str(val)
            # 跳过跨表公式（FULL 范围）及纯单目乘法公式；纯除法仅在目标列自身为 SCALE 时跳过
            if "!" in expr or _SIMPLE_MUL_RE.match(expr):
                continue
            m_div = _SIMPLE_DIV_RE.match(expr)
            if m_div:
                if c not in scale_set:
                    c1 = column_index_from_string(m_div.group(1))
                    c2 = column_index_from_string(m_div.group(3))
                    if c1 in scale_set and c2 in scale_set:
                        _union(c1, c2)
                continue
            cleaned = _QUOTED_STR_RE.sub("", expr)
            # 横向勾稽等式比较（如 IF(ROUND(D43,2)=ROUND(H43,2), IF(ROUND(E43,2)=ROUND(I43,2), ...), ...)）
            # 将每个等式比较两侧引用的 SCALE 列并入同一缩放组，保持同一时期左右两边平衡
            if "=" in cleaned[1:]:
                def _union_if_equalities(node_expr: str) -> None:
                    inner_if = _strip_outer_func(node_expr, "IF")
                    if inner_if is not None:
                        parts = _split_top_level_args(inner_if)
                        if not parts or len(parts) < 2:
                            return
                        cond = parts[0]
                        if "=" in cond:
                            sides = re.split(r"<=|>=|<>|=|<|>", cond, maxsplit=1)
                            if len(sides) == 2:
                                left_cols = [
                                    column_index_from_string(m.group(1))
                                    for m in _SINGLE_CELL_REF_RE.finditer(sides[0])
                                    if column_index_from_string(m.group(1)) in scale_set
                                ]
                                right_cols = [
                                    column_index_from_string(m.group(1))
                                    for m in _SINGLE_CELL_REF_RE.finditer(sides[1])
                                    if column_index_from_string(m.group(1)) in scale_set
                                ]
                                if left_cols and right_cols:
                                    anchor = left_cols[0]
                                    for cc in left_cols[1:] + right_cols:
                                        _union(anchor, cc)
                        for sub in parts[1:]:
                            _union_if_equalities(sub)
                        return
                    if "=" in node_expr:
                        sides = re.split(r"<=|>=|<>|=|<|>", node_expr, maxsplit=1)
                        if len(sides) == 2:
                            left_cols = [
                                column_index_from_string(m.group(1))
                                for m in _SINGLE_CELL_REF_RE.finditer(sides[0])
                                if column_index_from_string(m.group(1)) in scale_set
                            ]
                            right_cols = [
                                column_index_from_string(m.group(1))
                                for m in _SINGLE_CELL_REF_RE.finditer(sides[1])
                                if column_index_from_string(m.group(1)) in scale_set
                            ]
                            if left_cols and right_cols:
                                anchor = left_cols[0]
                                for cc in left_cols[1:] + right_cols:
                                    _union(anchor, cc)

                _union_if_equalities(cleaned[1:].strip())
            if not (re.search(r"\bSUM\s*\(", cleaned, re.IGNORECASE) or "+" in cleaned or "-" in cleaned):
                continue
            referenced_scale_cols: List[int] = []
            for m_rng in _RANGE_REF_RE.finditer(cleaned):
                c1 = column_index_from_string(m_rng.group(1))
                c2 = column_index_from_string(m_rng.group(3))
                for cc in range(min(c1, c2), max(c1, c2) + 1):
                    if cc in scale_set and cc not in referenced_scale_cols:
                        referenced_scale_cols.append(cc)
            for m_ref in _SINGLE_CELL_REF_RE.finditer(cleaned):
                cc = column_index_from_string(m_ref.group(1))
                if cc in scale_set and cc not in referenced_scale_cols:
                    referenced_scale_cols.append(cc)
            if not referenced_scale_cols:
                continue
            if c in scale_set:
                for cc in referenced_scale_cols:
                    _union(c, cc)
            elif len(referenced_scale_cols) >= 2:
                # KEEP / RATE_RATIO 复合公式（如 =(E+F)/D）引用的多个 SCALE 原子列必须共享同一缩放组
                anchor = referenced_scale_cols[0]
                for cc in referenced_scale_cols[1:]:
                    _union(anchor, cc)

    root_to_gid: Dict[int, str] = {}
    group_map: Dict[int, str] = {}
    seq = 1
    for c in sorted(scale_cols):
        root = _find(c)
        if root not in root_to_gid:
            root_to_gid[root] = f"{ws.title}_G{seq}"
            seq += 1
        group_map[c] = root_to_gid[root]
    return group_map


def _extract_formula_skeletons(
    ws,
    formula_cols: set[int],
    data_start_row: int,
    masked_headers: Dict[int, str],
) -> Dict[int, str]:
    """提取去实体化的列级公式骨架（只保留 COL_XX 与算子，抹除行号、字面量与业务名称）。"""
    skeletons: Dict[int, str] = {}
    for c in sorted(formula_cols):
        seen: List[str] = []
        for r in range(data_start_row, ws.max_row + 1):
            val = ws.cell(r, c).value
            if not is_formula(val):
                continue
            expr = str(val).strip()
            if "!" in expr:
                skel = "跨表公式（请读值视图）"
            else:
                skel = _QUOTED_STR_RE.sub('"<TEXT>"', expr[1:].strip())

                def _repl_rng(m: re.Match[str]) -> str:
                    c1 = column_index_from_string(m.group(1))
                    c2 = column_index_from_string(m.group(3))
                    h1 = masked_headers.get(c1, f"COL_{c1:02d}")
                    h2 = masked_headers.get(c2, f"COL_{c2:02d}")
                    return h1 if h1 == h2 else f"{h1}..{h2}"

                def _repl_ref(m: re.Match[str]) -> str:
                    cc = column_index_from_string(m.group(1))
                    return masked_headers.get(cc, f"COL_{cc:02d}")

                skel = _RANGE_REF_RE.sub(_repl_rng, skel)
                skel = _SINGLE_CELL_REF_RE.sub(_repl_ref, skel)
                skel = re.sub(r"\s+", " ", skel).strip()
            if skel and skel not in seen:
                seen.append(skel)
            if len(seen) >= 2:
                break
        if seen:
            skeletons[c] = " | ".join(seen)
    return skeletons


def split_formula_columns(ws, data_start_row: int, max_col: int) -> Tuple[set[int], set[int]]:
    """将工作表列显式划分为 (formula_cols, value_cols)，供值视图路由与公式保护使用。"""
    formula_cols: set[int] = set()
    value_cols: set[int] = set()
    for c in range(1, max_col + 1):
        has_formula = False
        for r in range(data_start_row, ws.max_row + 1):
            if is_formula(ws.cell(r, c).value):
                has_formula = True
                break
        if has_formula:
            formula_cols.add(c)
        else:
            value_cols.add(c)
    return formula_cols, value_cols
