# -*- coding: utf-8 -*-
"""第一刀拆分兼容性回归：旧导入路径、re-export 对象身份、依赖方向与门面签名冻结。

本文件只做轻量内存级检查：不跑真实大表、不依赖 Tk、不写项目目录。
"""

from __future__ import annotations

import ast
import importlib
import inspect
import os
import subprocess
import sys
from pathlib import Path

import pytest

PROJECT_ROOT = Path(__file__).resolve().parents[1]
CORE_DIR = PROJECT_ROOT / "core"

# 既有 tests/gui/main 从 core.pipeline 直接导入的 9 个符号（兼容面）
LEGACY_IMPORT_SYMBOLS = (
    "ERROR_PLACEHOLDER",
    "STANDARD_FIELD_MAPPING",
    "assign_scale_groups",
    "desensitize_xlsx",
    "detect_leading_summary_rows",
    "detect_summary_rows",
    "normalize_headers",
    "scrub_guide_leaks",
    "split_formula_columns",
)

# 第一刀搬走的 30 个顶层符号（18 函数 + 12 常量）的最终归属
MOVED_SYMBOLS = {
    "summary_rows": (
        "SUMMARY_KEYWORDS",
        "_CN_SUMMARY_SUFFIXES",
        "_SUMMARY_MAX_LABEL_LEN",
        "_AGG_FORMULA_RE",
        "_is_summary_label",
        "_is_aggregate_only_row",
        "detect_leading_summary_rows",
        "detect_summary_rows",
        "detect_mid_summary_rows",
    ),
    "formula_eval": (
        "_CELL_REF_RE",
        "_SIMPLE_MUL_RE",
        "_SIMPLE_DIV_RE",
        "_SIMPLE_SUM_RE",
        "_QUOTED_STR_RE",
        "_RANGE_REF_RE",
        "_SINGLE_CELL_REF_RE",
        "_COMPOSITE_RATIO_RE",
        "_CROSS_SHEET_CELL_RE",
        "_IF_OR_ROUND_RE",
        "_eval_simple_concat",
        "_eval_simple_mul",
        "_eval_add_sub_expr",
        "_eval_simple_div",
        "_eval_simple_sum",
        "_split_top_level_args",
        "_strip_outer_func",
        "_eval_scalar_expr",
        "_eval_if_args",
        "_eval_if_round_formula",
        "_infer_formula_col_factor",
        "assign_scale_groups",
        "_extract_formula_skeletons",
        "split_formula_columns",
    ),
    "values_view": (
        "ERROR_PLACEHOLDER",
        "_EXCEL_ERROR_LITERALS",
        "_cleanup_values_view_sheet",
    ),
    "guides": (
        "_collect_emitted_token_prefixes",
        "_load_scale_group_labels",
        "_infer_semantic_role",
        "scrub_guide_leaks",
    ),
}

# 四个新模块允许的 core 内部依赖（不得新增第五个内部模块或反向依赖 core.pipeline）
EXPECTED_INTERNAL_IMPORTS = {
    "summary_rows": set(),
    "formula_eval": {"core.numeric"},
    "values_view": set(),
    "guides": {"core.classifier", "core.vault"},
}

# 改前基线 str(inspect.signature(desensitize_xlsx))，逐字符冻结
EXPECTED_DESENSITIZE_SIGNATURE = (
    "(input_path: 'Path | str', output_path: 'Path | str', vault_path: 'Path | str', "
    "audit_path: 'Path | str', howtoread_path: 'Optional[Path | str]' = None, "
    "scale_factor: 'Optional[float]' = None, include_column_meaning: 'bool' = False, "
    "export_values_view: 'bool' = True, field_mapping: 'Optional[Dict[str, str]]' = None, "
    "multi_group_scaling: 'bool' = False, rng: 'Optional[random.Random]' = None, "
    "include_sheets: 'Optional[List[str]]' = None, round_ratios: 'Optional[int]' = None"
    ") -> 'Dict[str, object]'"
)


def _top_level_def_names(tree: ast.Module) -> set[str]:
    names: set[str] = set()
    for node in tree.body:
        if isinstance(node, (ast.FunctionDef, ast.AsyncFunctionDef)):
            names.add(node.name)
        elif isinstance(node, ast.Assign):
            names.update(t.id for t in node.targets if isinstance(t, ast.Name))
        elif isinstance(node, ast.AnnAssign) and isinstance(node.target, ast.Name):
            names.add(node.target.id)
    return names


def test_legacy_nine_symbols_importable_from_pipeline():
    from core.pipeline import (  # noqa: F401
        ERROR_PLACEHOLDER,
        STANDARD_FIELD_MAPPING,
        assign_scale_groups,
        desensitize_xlsx,
        detect_leading_summary_rows,
        detect_summary_rows,
        normalize_headers,
        scrub_guide_leaks,
        split_formula_columns,
    )

    assert len(LEGACY_IMPORT_SYMBOLS) == 9
    assert ERROR_PLACEHOLDER == "NO_DATA"
    assert isinstance(STANDARD_FIELD_MAPPING, dict) and STANDARD_FIELD_MAPPING
    for fn in (
        assign_scale_groups,
        desensitize_xlsx,
        detect_leading_summary_rows,
        detect_summary_rows,
        normalize_headers,
        scrub_guide_leaks,
        split_formula_columns,
    ):
        assert callable(fn)


@pytest.mark.parametrize("module_name", sorted(MOVED_SYMBOLS))
def test_new_module_imports_without_pipeline(module_name, tmp_path):
    """新模块可在全新解释器中单独导入，且导入过程不会拉起 core.pipeline。"""
    code = (
        "import importlib, sys\n"
        f"m = importlib.import_module('core.{module_name}')\n"
        "assert 'core.pipeline' not in sys.modules, sorted(sys.modules)\n"
        "print(m.__name__)\n"
    )
    env = dict(os.environ, PYTHONDONTWRITEBYTECODE="1", PYTHONPATH=str(PROJECT_ROOT))
    proc = subprocess.run(
        [sys.executable, "-c", code],
        cwd=str(tmp_path),
        env=env,
        capture_output=True,
        text=True,
        timeout=120,
    )
    assert proc.returncode == 0, proc.stderr
    assert proc.stdout.strip() == f"core.{module_name}"


@pytest.mark.parametrize(
    ("module_name", "symbol"),
    [(m, s) for m in sorted(MOVED_SYMBOLS) for s in MOVED_SYMBOLS[m]],
)
def test_moved_symbols_reexported_as_same_object(module_name, symbol):
    """core.pipeline 上的旧私有/公开导入路径仍是新模块里的同一个对象。"""
    pipeline = importlib.import_module("core.pipeline")
    module = importlib.import_module(f"core.{module_name}")
    assert hasattr(module, symbol), f"{module_name}.{symbol} 缺失"
    assert hasattr(pipeline, symbol), f"core.pipeline 未 re-export {symbol}"
    assert getattr(pipeline, symbol) is getattr(module, symbol)


@pytest.mark.parametrize("module_name", sorted(MOVED_SYMBOLS))
def test_new_module_dependency_direction(module_name):
    """AST 校验：不 import core.pipeline、不引入新第三方依赖、内部依赖符合白名单。"""
    source = (CORE_DIR / f"{module_name}.py").read_text(encoding="utf-8")
    tree = ast.parse(source)
    imported: list[str] = []
    for node in ast.walk(tree):
        if isinstance(node, ast.Import):
            imported.extend(alias.name for alias in node.names)
        elif isinstance(node, ast.ImportFrom):
            assert node.level == 0, f"{module_name} 不应使用相对导入"
            imported.append(node.module or "")
    internal = set()
    for name in imported:
        assert name != "core.pipeline" and not name.startswith("core.pipeline."), name
        root = name.split(".")[0]
        if name == "core" or name.startswith("core."):
            internal.add(name)
            continue
        assert root in sys.stdlib_module_names or root == "openpyxl", f"新增依赖: {name}"
    assert internal == EXPECTED_INTERNAL_IMPORTS[module_name]


@pytest.mark.parametrize("module_name", sorted(MOVED_SYMBOLS))
def test_new_module_top_level_defs_match_manifest(module_name):
    """新模块只包含清单内的顶层函数/常量，门面符号没有被重复定义。"""
    source = (CORE_DIR / f"{module_name}.py").read_text(encoding="utf-8")
    tree = ast.parse(source)
    assert _top_level_def_names(tree) == set(MOVED_SYMBOLS[module_name])


def test_desensitize_signature_frozen():
    from core.pipeline import desensitize_xlsx

    assert desensitize_xlsx.__module__ == "core.pipeline"
    assert str(inspect.signature(desensitize_xlsx)) == EXPECTED_DESENSITIZE_SIGNATURE


def test_unmoved_helpers_stay_in_pipeline():
    pipeline = importlib.import_module("core.pipeline")
    assert pipeline.normalize_headers.__module__ == "core.pipeline"
    assert isinstance(pipeline.STANDARD_FIELD_MAPPING, dict)
    assert isinstance(pipeline.STANDARD_FIELD_ROUTING, dict)
    assert pipeline.desensitize_xlsx.__module__ == "core.pipeline"
    for module_name in MOVED_SYMBOLS:
        module = importlib.import_module(f"core.{module_name}")
        assert not hasattr(module, "normalize_headers")
        assert not hasattr(module, "desensitize_xlsx")
    assert pipeline.normalize_headers({1: " 供应商 ", 2: "未收录列 "}) == {1: "supplier", 2: "未收录列"}


def test_lightweight_helper_behavior_after_move():
    """小内存工作簿冒烟：汇总行探测、公式求值、值视图净化、指引闸门走新模块。"""
    from openpyxl import Workbook

    from core.formula_eval import (
        _eval_simple_concat,
        _eval_simple_div,
        _eval_simple_mul,
        _eval_simple_sum,
        split_formula_columns,
    )
    from core.guides import scrub_guide_leaks
    from core.summary_rows import detect_summary_rows
    from core.values_view import _cleanup_values_view_sheet

    wb = Workbook()
    ws = wb.active
    ws.append(["名称", "数量", "单价", "金额", "拼接"])
    ws.append(["甲", 2, 3, "=B2*C2", '="A"&B2'])
    ws.append(["乙", 4, 5, "=B3*C3", '="B"&B3'])
    ws.append(["合计", "=SUM(B2:B3)", None, "=SUM(D2:D3)", None])

    assert _eval_simple_mul("=B2*C2", ws) == (True, 6)
    assert _eval_simple_div("=C2/B2", ws) == (True, 1.5)
    assert _eval_simple_sum("=SUM(B2:B3)", ws) == (True, 6.0)
    assert _eval_simple_concat('="A"&B2', ws) == (True, "A2")
    assert detect_summary_rows(ws, 2) == [4]
    formula_cols, value_cols = split_formula_columns(ws, 2, 5)
    assert formula_cols == {2, 4, 5}
    assert value_cols == {1, 3}

    wb_vals = Workbook()
    ws_vals = wb_vals.active
    ws_vals.append([None, "数量"])
    ws_vals.append(["#DIV/0!", 5])
    ws_vals.append([None, None])
    stats = _cleanup_values_view_sheet(ws_vals, header_rows=[1])
    assert stats == {
        "replaced_errors": 1,
        "filled_headers": 1,
        "trimmed_rows": 1,
        "trimmed_cols": 0,
    }
    assert ws_vals["A1"].value == "COL_01"
    assert ws_vals["A2"].value == "NO_DATA"

    cleaned, hits = scrub_guide_leaks("实体甲 系数 0.1234 保留", ["实体甲", "实体乙"], [0.1234])
    assert hits == 2
    assert "实体甲" not in cleaned and "0.1234" not in cleaned
