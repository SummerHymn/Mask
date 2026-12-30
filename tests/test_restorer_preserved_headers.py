"""Regression tests for Restorer numeric inverse-scaling with preserved financial headers."""

from __future__ import annotations

import random
import sqlite3
from pathlib import Path

import openpyxl

from core.pipeline import desensitize_xlsx
from core.restorer import Restorer


def test_roundtrip_preserved_amount_header_mixed_row(tmp_path: Path) -> None:
    src = tmp_path / "mixed.xlsx"
    masked = tmp_path / "masked.xlsx"
    vault = tmp_path / "vault.db"
    audit = tmp_path / "audit.md"
    restored = tmp_path / "restored.xlsx"

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    ws.append(["供应商", "品种", "金额", "备注"])
    ws.append(["甲测试公司", "示例品A", 100.0, "联系13812345678"])
    ws.append(["乙测试公司", "示例品B", 200.0, "正常"])
    ws.append(["丙测试公司", "示例品C", 300.0, "复核"])
    ws.append(["合计", None, "=SUM(C2:C4)", None])
    wb.save(str(src))
    wb.close()

    desensitize_xlsx(src, masked, vault, audit, scale_factor=2.0)

    # Confirm 金额 stayed preserved (not replaced by COL_03) while numeric value was scaled
    m_wb = openpyxl.load_workbook(str(masked), data_only=False)
    m_ws = m_wb["Sheet1"]
    assert m_ws["A1"].value == "COL_01"
    assert m_ws["C1"].value == "金额"
    assert m_ws["C2"].value == 200.0
    m_wb.close()

    stats = Restorer(vault).restore_file(masked, restored)
    assert stats.numeric_restorations == 3
    assert stats.warnings == []

    r_wb = openpyxl.load_workbook(str(restored), data_only=False)
    r_ws = r_wb["Sheet1"]
    assert r_ws["A1"].value == "供应商"
    assert r_ws["C1"].value == "金额"
    assert r_ws["A2"].value == "甲测试公司"
    assert r_ws["B2"].value == "示例品A"
    assert r_ws["C2"].value == 100.0
    assert r_ws["C3"].value == 200.0
    assert r_ws["C4"].value == 300.0
    assert r_ws["D2"].value == "联系13812345678"
    assert r_ws["C5"].value == "=SUM(C2:C4)"
    r_wb.close()


def test_roundtrip_all_preserved_duplicate_headers_different_groups(tmp_path: Path) -> None:
    src = tmp_path / "bs_dup.xlsx"
    masked = tmp_path / "masked.xlsx"
    vault = tmp_path / "vault.db"
    audit = tmp_path / "audit.md"
    restored = tmp_path / "restored.xlsx"

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "资产负债表"
    ws.append(["资产", "行次 ", "年初数", "期末数", "负债和所有者权益（或股东权益）", "行次 ", "年初数", "期末数"])
    ws.append(["货币资金", 1, 100.0, 150.0, "短期借款", 1, 500.0, 620.0])
    ws.append(["应收账款", 2, 200.0, 260.0, "应付账款", 2, 700.0, 810.0])
    ws.append(["存货", 3, 300.0, 390.0, "实收资本", 3, 900.0, 950.0])
    ws.append(["流动资产合计", 4, "=SUM(C2:C4)", "=SUM(D2:D4)", "合计", 4, "=SUM(G2:G4)", "=SUM(H2:H4)"])
    wb.save(str(src))
    wb.close()

    desensitize_xlsx(src, masked, vault, audit, multi_group_scaling=True, rng=random.Random(42))

    # Ensure header_columns kept both duplicate 年初数 / 期末数 entries by col_index
    conn = sqlite3.connect(str(vault))
    hdr_rows = conn.execute(
        "SELECT col_index, col_token, raw_header FROM header_columns WHERE sheet_name='资产负债表' ORDER BY col_index"
    ).fetchall()
    scale_rows = dict(conn.execute("SELECT column_key, scale_factor FROM numeric_scale").fetchall())
    conn.close()
    assert len(hdr_rows) == 8
    assert hdr_rows[2][1] == "COL_03" and hdr_rows[2][2].strip() == "年初数"
    assert hdr_rows[6][1] == "COL_07" and hdr_rows[6][2].strip() == "年初数"
    # Without IF(ROUND) equation, left/right 年初数 got independent scale factors
    assert scale_rows["资产负债表:COL_03"] != scale_rows["资产负债表:COL_07"]

    # Confirm zero COL_XX headers remain on the masked sheet
    m_wb = openpyxl.load_workbook(str(masked), data_only=False)
    m_headers = [m_wb["资产负债表"].cell(1, c).value for c in range(1, 9)]
    m_wb.close()
    assert all(not str(h).startswith("COL_") for h in m_headers)

    stats = Restorer(vault).restore_file(masked, restored)
    assert stats.numeric_restorations == 12
    assert stats.warnings == []

    r_wb = openpyxl.load_workbook(str(restored), data_only=False)
    r_ws = r_wb["资产负债表"]
    assert abs(r_ws["C2"].value - 100.0) < 1e-2
    assert abs(r_ws["D2"].value - 150.0) < 1e-2
    assert abs(r_ws["G2"].value - 500.0) < 1e-2
    assert abs(r_ws["H2"].value - 620.0) < 1e-2
    assert abs(r_ws["C4"].value - 300.0) < 1e-2
    assert abs(r_ws["H4"].value - 950.0) < 1e-2
    assert r_ws["C5"].value == "=SUM(C2:C4)"
    assert r_ws["G5"].value == "=SUM(G2:G4)"
    r_wb.close()


def test_roundtrip_legacy_vault_without_header_columns_table(tmp_path: Path) -> None:
    src = tmp_path / "legacy.xlsx"
    masked = tmp_path / "masked.xlsx"
    vault = tmp_path / "vault.db"
    audit = tmp_path / "audit.md"
    restored = tmp_path / "restored.xlsx"

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "资产负债表"
    ws.append(["资产", "行次", "年初数", "期末数", "负债和所有者权益", "行次", "年初数", "期末数"])
    ws.append(["货币资金", 1, 100.0, 120.0, "短期借款", 1, 400.0, 500.0])
    ws.append(["应收账款", 2, 200.0, 220.0, "应付账款", 2, 600.0, 700.0])
    ws.append(["存货", 3, 300.0, 320.0, "实收资本", 3, 800.0, 900.0])
    wb.save(str(src))
    wb.close()

    desensitize_xlsx(src, masked, vault, audit, scale_factor=2.5)

    # Simulate legacy v0.5.3 vault.db lacking header_columns table
    conn = sqlite3.connect(str(vault))
    conn.execute("DROP TABLE header_columns")
    conn.commit()
    conn.close()

    stats = Restorer(vault).restore_file(masked, restored)
    assert stats.numeric_restorations == 12
    assert stats.warnings == []

    r_wb = openpyxl.load_workbook(str(restored), data_only=False)
    r_ws = r_wb["资产负债表"]
    assert r_ws["C2"].value == 100.0
    assert r_ws["D2"].value == 120.0
    assert r_ws["G2"].value == 400.0
    assert r_ws["H2"].value == 500.0
    r_wb.close()


def test_ambiguous_swapped_preserved_headers_warn_and_skip(tmp_path: Path) -> None:
    src = tmp_path / "swap.xlsx"
    masked = tmp_path / "masked.xlsx"
    tampered = tmp_path / "tampered.xlsx"
    vault = tmp_path / "vault.db"
    audit = tmp_path / "audit.md"
    restored = tmp_path / "restored.xlsx"

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    ws.append(["项目", "年初数", "期末数"])
    ws.append(["A", 100.0, 200.0])
    ws.append(["B", 300.0, 400.0])
    ws.append(["C", 500.0, 600.0])
    wb.save(str(src))
    wb.close()

    desensitize_xlsx(src, masked, vault, audit, multi_group_scaling=True, rng=random.Random(7))

    # Swap 年初数 <-> 期末数 headers in masked workbook
    m_wb = openpyxl.load_workbook(str(masked), data_only=False)
    m_ws = m_wb["Sheet1"]
    m_ws["B1"].value = "期末数"
    m_ws["C1"].value = "年初数"
    orig_b2 = m_ws["B2"].value
    orig_c2 = m_ws["C2"].value
    m_wb.save(str(tampered))
    m_wb.close()

    stats = Restorer(vault).restore_file(tampered, restored)
    assert any("RESTORE_HEADER_AMBIGUOUS" in w for w in stats.warnings)
    assert stats.numeric_restorations == 0

    r_wb = openpyxl.load_workbook(str(restored), data_only=False)
    r_ws = r_wb["Sheet1"]
    # Must NOT apply the wrong scale factor
    assert r_ws["B2"].value == orig_b2
    assert r_ws["C2"].value == orig_c2
    r_wb.close()
