"""资产负债表脱敏质量 4 项修复的单元测试。"""

from __future__ import annotations

import random
import sqlite3
from pathlib import Path

import openpyxl
import pytest

from core.pipeline import desensitize_xlsx
from core.restorer import Restorer


def test_horizontal_reconciliation_if_round_same_group_and_balance(tmp_path: Path):
    in_path = tmp_path / "bs_reconcile.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "资产负债表"
    ws.append(["资产", "行次", "年初数", "期末数", "负债和所有者权益（或股东权益）", "行次", "年初数", "期末数"])
    ws.append(["货币资金", 1, 300.0, 350.0, "短期借款", 1, 200.0, 225.0])
    ws.append(["流动资产", 2, 300.0, 350.0, "流动负债", 2, 200.0, 225.0])
    ws.append(["非流动资产", 3, 400.0, 500.0, "所有者权益", 3, 600.0, 750.0])
    ws.append(["资产合计", 4, "=SUM(C2:C4)", "=SUM(D2:D4)", "负债和所有者权益总计", 4, "=SUM(G2:G4)", "=SUM(H2:H4)"])
    # 横向勾稽校验公式（对应资产负债表 R45 形态）
    ws.append([
        '=IF(ROUND(C5,2)=ROUND(G5,2),IF(ROUND(D5,2)=ROUND(H5,2),"","提示：期末不等"),"提示：年初不等")'
    ])
    wb.save(str(in_path))

    vault_path = tmp_path / "vault.db"
    result = desensitize_xlsx(
        in_path,
        tmp_path / "masked.xlsx",
        vault_path,
        tmp_path / "audit.md",
        export_values_view=True,
        rng=random.Random(20261230),
    )

    conn = sqlite3.connect(str(vault_path))
    rows = conn.execute("SELECT column_key, scale_factor, group_id FROM numeric_scale").fetchall()
    conn.close()
    by_col = {k.split(":")[1]: (float(f), g) for k, f, g in rows}

    # 年初数左右两侧 (COL_03 vs COL_07) 必须同组同系数
    assert by_col["COL_03"][1] == by_col["COL_07"][1]
    assert abs(by_col["COL_03"][0] - by_col["COL_07"][0]) < 1e-9
    # 期末数左右两侧 (COL_04 vs COL_08) 必须同组同系数
    assert by_col["COL_04"][1] == by_col["COL_08"][1]
    assert abs(by_col["COL_04"][0] - by_col["COL_08"][0]) < 1e-9

    wb_v = openpyxl.load_workbook(str(result["values_view_path"]), data_only=True)
    ws_v = wb_v["资产负债表"]
    assert abs(float(ws_v.cell(5, 3).value) - float(ws_v.cell(5, 7).value)) < 1e-4
    assert abs(float(ws_v.cell(5, 4).value) - float(ws_v.cell(5, 8).value)) < 1e-4
    assert ws_v.cell(6, 1).value in ("", None)
    wb_v.close()

    # howtoread_llm.md 包含同组 Excel 公式使用建议
    guide = Path(result["howtoread_llm_path"]).read_text(encoding="utf-8")
    assert "同一缩放组" in guide
    assert "SUM" in guide and "AVERAGE" in guide and "IF" in guide


def test_cross_sheet_if_footer_no_plaintext_leak(tmp_path: Path):
    in_path = tmp_path / "cross_sheet_footer.xlsx"
    wb = openpyxl.Workbook()
    ws_info = wb.active
    ws_info.title = "公共信息表"
    ws_info.append(["字段", "取值"])
    ws_info.append(["制表人", "张三测试员"])
    ws_info.append(["审核人", "李四测试员"])
    ws_info.append(["地址", "某市某区某路1号"])
    ws_info.append(["备注", "内部测试"])

    ws_bs = wb.create_sheet("资产负债表")
    ws_bs.append(["项目", "年初数", "期末数"])
    ws_bs.append(["货币资金", 100.0, 200.0])
    ws_bs.append(["应收账款", 50.0, 60.0])
    ws_bs.append(["制表人：", '=IF(公共信息表!B2="","",公共信息表!B2)', None])
    wb.save(str(in_path))

    result = desensitize_xlsx(
        in_path,
        tmp_path / "masked.xlsx",
        tmp_path / "vault.db",
        tmp_path / "audit.md",
        export_values_view=True,
        rng=random.Random(20261230),
    )

    wb_v = openpyxl.load_workbook(str(result["values_view_path"]), data_only=True)
    footer_val = wb_v["资产负债表"].cell(4, 2).value
    src_val = wb_v["公共信息表"].cell(2, 2).value
    wb_v.close()

    assert footer_val != "张三测试员"
    assert footer_val == src_val
    assert str(footer_val).startswith("NOTE_")


def test_standard_generic_financial_headers_preserved(tmp_path: Path):
    in_path = tmp_path / "fin_headers.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "资产负债表"
    headers = ["资产", "行次", "年初数", "期末数", "负债和所有者权益（或股东权益）", "本月数", "本年累计", "项目"]
    ws.append(headers)
    ws.append(["货币资金", 1, 100, 120, "短期借款", 10, 20, "现金"])
    ws.append(["应收账款", 2, 200, 220, "应付账款", 30, 40, "银行"])
    ws.append(["存货", 3, 300, 320, "实收资本", 50, 60, "其他"])
    wb.save(str(in_path))

    result = desensitize_xlsx(
        in_path,
        tmp_path / "masked.xlsx",
        tmp_path / "vault.db",
        tmp_path / "audit.md",
        export_values_view=True,
        rng=random.Random(20261230),
    )

    for p in (result["output_path"], result["values_view_path"]):
        wb_out = openpyxl.load_workbook(str(p), data_only=True)
        got = [wb_out["资产负债表"].cell(1, c).value for c in range(1, len(headers) + 1)]
        wb_out.close()
        assert got == headers


def test_restore_rejects_values_for_llm_xlsx(tmp_path: Path):
    in_path = tmp_path / "sample.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    ws.append(["供应商", "金额"])
    ws.append(["甲公司", 100.0])
    ws.append(["乙公司", 200.0])
    wb.save(str(in_path))

    vault_path = tmp_path / "vault.db"
    result = desensitize_xlsx(
        in_path,
        tmp_path / "masked.xlsx",
        vault_path,
        tmp_path / "audit.md",
        export_values_view=True,
        rng=random.Random(20261230),
    )

    restorer = Restorer(vault_path)
    with pytest.raises(ValueError, match="masked\\.xlsx"):
        restorer.restore_file(result["values_view_path"], tmp_path / "bad_restore.xlsx")
