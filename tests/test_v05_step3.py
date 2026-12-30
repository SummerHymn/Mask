"""V0.5 STEP_3 单元测试：LLM 值视图结构净化（错误值->NO_DATA、补齐空表头 COL_XX、裁剪尾随全空行列）。"""

from __future__ import annotations

from pathlib import Path

import openpyxl
import pytest

from core.pipeline import ERROR_PLACEHOLDER, desensitize_xlsx
from core.restorer import Restorer


def test_values_view_cleanup_and_restore_alignment(tmp_path: Path) -> None:
    src = tmp_path / "dirty_tail.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "明细"
    ws.append(["供应商", "采购数量", None, "合格率"])
    ws.append(["华康药业", 100, "备注一", "#DIV/0!"])
    ws.append(["恒生药业", 200, "备注二", "#N/A"])
    ws.append(["测试药业", 50, "备注三", "#VALUE!"])
    # 制造尾随全空行与尾随全空列
    ws.cell(15, 25, value=None)
    wb.save(str(src))

    out_xlsx = tmp_path / "masked.xlsx"
    vault_db = tmp_path / "vault.db"
    res = desensitize_xlsx(
        input_path=src,
        output_path=out_xlsx,
        vault_path=vault_db,
        audit_path=tmp_path / "audit.md",
        scale_factor=1.5,
        export_values_view=True,
        field_mapping={
            "供应商": "supplier",
            "采购数量": "quantity",
            "合格率": "pass_rate",
        },
    )

    # 1. 公式保留版保留原始错误字面量与未裁剪坐标
    wb_f = openpyxl.load_workbook(str(out_xlsx), data_only=False)
    ws_f = wb_f["明细"]
    assert ws_f.cell(2, 4).value == "#DIV/0!"
    assert ws_f.cell(3, 4).value == "#N/A"
    assert ws_f.cell(4, 4).value == "#VALUE!"

    # 2. LLM 值视图完成净化
    wb_v = openpyxl.load_workbook(str(res["values_view_path"]), data_only=True)
    ws_v = wb_v["明细"]
    assert ws_v.max_row == 4
    assert ws_v.max_column == 4
    # 无残留 Excel 错误字面量，统一为 NO_DATA
    for r in (2, 3, 4):
        assert ws_v.cell(r, 4).value == ERROR_PLACEHOLDER
    # 空表头活跃列补齐稳定 COL_03
    assert ws_v.cell(1, 3).value == "COL_03"

    # 3. 逆脱敏与净化后的值视图完全对齐
    restored_xlsx = tmp_path / "restored.xlsx"
    stats = Restorer(vault_db).restore_file(res["values_view_path"], restored_xlsx, allow_values_view=True)
    assert stats.header_restorations >= 3
    wb_r = openpyxl.load_workbook(str(restored_xlsx), data_only=True)
    ws_r = wb_r["明细"]
    assert ws_r.cell(1, 1).value == "供应商"
    assert ws_r.cell(1, 2).value == "采购数量"
    assert ws_r.cell(1, 4).value == "合格率"
    assert ws_r.cell(2, 1).value == "华康药业"
    assert ws_r.cell(2, 2).value == pytest.approx(100, abs=1e-3)
    assert ws_r.cell(2, 4).value == ERROR_PLACEHOLDER
