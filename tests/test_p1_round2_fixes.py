"""P1 第二刀单元测试：逐 Sheet 容错、IF/ROUND/跨表最小求值、.xls 同表同组缩放。"""

from __future__ import annotations

import random
import sqlite3
import sys
import types
from pathlib import Path

import openpyxl

from core.formula_eval import _eval_if_round_formula, assign_scale_groups
from core.pipeline import desensitize_xlsx


def test_skip_empty_sheet_without_aborting_workbook(tmp_path: Path):
    in_path = tmp_path / "with_empty.xlsx"
    wb = openpyxl.Workbook()
    ws_empty = wb.active
    ws_empty.title = "Sheet2"  # 纯空白占位页

    ws_empty2 = wb.create_sheet("Sheet3")  # 第二张纯空白占位页
    ws_empty2.cell(1, 1, value="   ")

    ws_data = wb.create_sheet("PAYROLL")
    ws_data.append(["员工姓名", "基本工资"])
    ws_data.append(["张三", 8000])
    ws_data.append(["李四", 9500])
    ws_data.append(["王五", 11000])
    wb.save(str(in_path))

    result = desensitize_xlsx(
        in_path,
        tmp_path / "masked.xlsx",
        tmp_path / "vault.db",
        tmp_path / "audit.md",
        export_values_view=True,
        rng=random.Random(20261230),
    )

    skipped = [w for w in result["warnings"] if "SKIPPED_EMPTY_SHEET" in w]
    assert len(skipped) == 2
    assert any("Sheet2" in w for w in skipped)
    assert any("Sheet3" in w for w in skipped)
    assert Path(result["output_path"]).exists()
    assert Path(result["values_view_path"]).exists()

    wb_v = openpyxl.load_workbook(str(result["values_view_path"]), data_only=True)
    assert wb_v["PAYROLL"].cell(2, 1).value != "张三"
    wb_v.close()


def test_skip_unheadered_sheet_keeps_workbook_and_yellow_health(tmp_path: Path):
    in_path = tmp_path / "with_unheadered.xlsx"
    wb = openpyxl.Workbook()
    ws_bad = wb.active
    ws_bad.title = "DetailNotes"
    # 长文本 + 数值行，触发 detect_headers 非空但无可信表头 ValueError
    ws_bad.append(["CONDENSED CONSOLIDATED STATEMENT OF EQUITY DETAILS", 1234, 5678])
    ws_bad.append(["Beginning balance adjustment item", 900, 800])

    ws_ok = wb.create_sheet("Summary")
    ws_ok.append(["供应商", "金额"])
    ws_ok.append(["甲公司", 1000])
    ws_ok.append(["乙公司", 2000])
    ws_ok.append(["丙公司", 3000])
    wb.save(str(in_path))

    result = desensitize_xlsx(
        in_path,
        tmp_path / "masked.xlsx",
        tmp_path / "vault.db",
        tmp_path / "audit.md",
        export_values_view=True,
        rng=random.Random(20261230),
    )

    unhdr_warns = [w for w in result["warnings"] if "SKIPPED_UNHEADERED_SHEET" in w]
    assert len(unhdr_warns) == 1
    assert "DetailNotes" in unhdr_warns[0]

    hygiene = next(h for h in result["health_checks"] if h["key"] == "hygiene_check")
    assert hygiene["level"] == "YELLOW"
    assert "跳过表头探测" in hygiene["message"]

    wb_v = openpyxl.load_workbook(str(result["values_view_path"]), data_only=True)
    # 正常 Sheet 正常脱敏，未表头 Sheet 原样保留
    assert wb_v["Summary"].cell(2, 1).value != "甲公司"
    assert wb_v["DetailNotes"].cell(1, 2).value == 1234
    wb_v.close()


def test_eval_round_cross_sheet_if_and_nested_if():
    wb = openpyxl.Workbook()
    ws_info = wb.active
    ws_info.title = "公共信息表"
    ws_info.cell(9, 2, value=None)
    ws_info.cell(10, 2, value="2026-05-31")

    ws_bs = wb.create_sheet("资产负债表")
    ws_bs.cell(43, 4, value=100.004)  # D43
    ws_bs.cell(43, 8, value=100.001)  # H43
    ws_bs.cell(43, 5, value=200.10)   # E43
    ws_bs.cell(43, 9, value=200.10)   # I43

    # ROUND
    ok, val = _eval_if_round_formula("=ROUND(D43,2)", ws_bs, wb_vals=wb)
    assert ok is True and val == 100.0

    # 跨表 IF 空值判断
    ok, val = _eval_if_round_formula('=IF(公共信息表!B9="","",公共信息表!B9)', ws_bs, wb_vals=wb)
    assert ok is True and val == ""

    ok, val = _eval_if_round_formula('=IF(公共信息表!B10="","",公共信息表!B10)', ws_bs, wb_vals=wb)
    assert ok is True and val == "2026-05-31"

    # 嵌套 IF(ROUND(...)=ROUND(...), IF(...), "提示...")
    formula_b45 = (
        '=IF(ROUND(D43,2)=ROUND(H43,2),'
        'IF(ROUND(E43,2)=ROUND(I43,2),"","提示：资产总计期末数与负债和所有者权益（或股东权益）总计期末数不等"),'
        '"提示：资产总计年初数与负债和所有者权益（或股东权益）总计年初数不等")'
    )
    ok, val = _eval_if_round_formula(formula_b45, ws_bs, wb_vals=wb)
    assert ok is True and val == ""

    ws_bs.cell(43, 9, value=250.00)
    ok, val = _eval_if_round_formula(formula_b45, ws_bs, wb_vals=wb)
    assert ok is True and val == "提示：资产总计期末数与负债和所有者权益（或股东权益）总计期末数不等"

    wb.close()


def test_xls_same_sheet_same_group_scaling(monkeypatch, tmp_path: Path):
    wb_mem = openpyxl.Workbook()
    ws_mem = wb_mem.active
    ws_mem.title = "Sheet1"
    # 直接测试 assign_scale_groups 的 same_sheet_group 开关
    groups = assign_scale_groups(ws_mem, [2, 3, 4], formula_cols=set(), data_start_row=2, same_sheet_group=True)
    assert groups == {2: "Sheet1_XLS_G1", 3: "Sheet1_XLS_G1", 4: "Sheet1_XLS_G1"}
    wb_mem.close()

    # 端到端 mock .xls 验证 vault numeric_scale 共享同组与同一系数
    mod = types.ModuleType("xlrd")
    mod.XL_CELL_EMPTY = 0
    mod.XL_CELL_TEXT = 1
    mod.XL_CELL_NUMBER = 2
    mod.XL_CELL_DATE = 3
    mod.XL_CELL_BOOLEAN = 4
    mod.XL_CELL_ERROR = 5
    mod.XL_CELL_BLANK = 6
    mod.error_text_from_code = {}
    xldate_mod = types.ModuleType("xlrd.xldate")
    mod.xldate = xldate_mod

    rows = [
        [(1, "项目"), (1, "年初数"), (1, "期末数"), (1, "差额")],
        [(1, "货币资金"), (2, 100.0), (2, 150.0), (2, 50.0)],
        [(1, "应收账款"), (2, 200.0), (2, 260.0), (2, 60.0)],
        [(1, "存货"), (2, 300.0), (2, 390.0), (2, 90.0)],
    ]

    class _FakeSheet:
        name = "资产负债表"
        nrows = len(rows)
        ncols = 4
        merged_cells = []

        def row_types(self, r):
            return [c[0] for c in rows[r]]

        def row_values(self, r):
            return [c[1] for c in rows[r]]

    class _FakeBook:
        datemode = 0

        def sheets(self):
            return [_FakeSheet()]

        def release_resources(self):
            pass

    mod.open_workbook = lambda path, formatting_info=False: _FakeBook()
    monkeypatch.setitem(sys.modules, "xlrd", mod)

    xls_in = tmp_path / "bs.xls"
    xls_in.write_bytes(b"mock")
    vault_path = tmp_path / "vault.db"

    result = desensitize_xlsx(
        xls_in,
        tmp_path / "masked.xlsx",
        vault_path,
        tmp_path / "audit.md",
        export_values_view=True,
        rng=random.Random(20261230),
    )

    assert any("XLS_SAME_SHEET_GROUP" in w for w in result["warnings"])
    llm_guide = Path(result["howtoread_llm_path"]).read_text(encoding="utf-8")
    assert "XLS_G1" in llm_guide

    conn = sqlite3.connect(str(vault_path))
    rows_scale = conn.execute("SELECT column_key, scale_factor, group_id FROM numeric_scale").fetchall()
    conn.close()
    assert len(rows_scale) == 3
    assert len({r[2] for r in rows_scale}) == 1
    assert rows_scale[0][2] == "资产负债表_XLS_G1"
    assert len({round(float(r[1]), 10) for r in rows_scale}) == 1
