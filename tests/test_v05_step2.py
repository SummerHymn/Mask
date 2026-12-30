"""V0.5 STEP_2 单元测试：多缩放组独立随机系数、旧库 group_id 迁移、公式继承与逆还原。"""

from __future__ import annotations

import random
import sqlite3
from pathlib import Path

import openpyxl
import pytest

from core.numeric import sample_scale_factor
from core.pipeline import assign_scale_groups, desensitize_xlsx
from core.restorer import Restorer
from core.vault import Vault


def test_sample_scale_factor_bounds_and_avoids_clean_values() -> None:
    rng = random.Random(42)
    seen = set()
    for _ in range(100):
        k = sample_scale_factor(rng=rng)
        assert (0.23 <= k <= 0.79) or (1.31 <= k <= 4.87)
        assert abs(k - 1.0) > 1e-6
        assert abs(k - round(k)) > 1e-6
        seen.add(k)
    assert len(seen) > 80


def test_vault_migrates_legacy_numeric_scale_adds_group_id(tmp_path: Path) -> None:
    db_path = tmp_path / "legacy.db"
    con = sqlite3.connect(str(db_path))
    con.execute(
        """
        CREATE TABLE numeric_scale (
            column_key TEXT PRIMARY KEY,
            scale_factor REAL NOT NULL
        )
        """
    )
    con.execute("INSERT INTO numeric_scale (column_key, scale_factor) VALUES ('S1:COL_01', 1.37)")
    con.commit()
    con.close()

    with Vault(db_path) as vault:
        cols = {r[1] for r in vault.conn.execute("PRAGMA table_info(numeric_scale)").fetchall()}
        assert "group_id" in cols
        assert vault.get_or_create_scale("S1:COL_01", 9.99, group_id="S1_G1") == pytest.approx(1.37)
        row = vault.conn.execute(
            "SELECT scale_factor, group_id FROM numeric_scale WHERE column_key = 'S1:COL_01'"
        ).fetchone()
        assert row == (pytest.approx(1.37), "S1_G1")


def test_multi_group_random_scaling_reconciliation_and_restore(tmp_path: Path) -> None:
    src = tmp_path / "multi_group.xlsx"
    wb = openpyxl.Workbook()

    ws1 = wb.active
    ws1.title = "采购单"
    ws1.append(["供应商", "采购数量", "交易单价", "采购金额", "反推单价"])
    ws1.append(["华康药业", 100, 20, "=B2*C2", "=D2/B2"])
    ws1.append(["恒生药业", 300, 40, "=B3*C3", "=D3/B3"])
    ws1.append(["总计", "=SUM(B2:B3)", None, "=SUM(D2:D3)", None])

    ws2 = wb.create_sheet("入库单")
    ws2.append(["供应商", "入库数量"])
    ws2.append(["华康药业", 80])
    ws2.append(["恒生药业", 220])
    ws2.append(["总计", "=SUM(B2:B3)"])
    wb.save(str(src))

    # 验证单表分组：B 与 C 未通过 SUM/+/- 耦合，应分属不同组
    wb_check = openpyxl.load_workbook(str(src), data_only=False)
    gmap = assign_scale_groups(wb_check["采购单"], [2, 3, 4, 5], {4, 5}, data_start_row=2)
    assert gmap[2] != gmap[3]

    out_xlsx = tmp_path / "masked.xlsx"
    vault_db = tmp_path / "vault.db"
    res = desensitize_xlsx(
        input_path=src,
        output_path=out_xlsx,
        vault_path=vault_db,
        audit_path=tmp_path / "audit.md",
        scale_factor=None,  # 触发多缩放组独立随机系数
        rng=random.Random(2026),
        export_values_view=True,
        field_mapping={
            "供应商": "supplier",
            "采购数量": "quantity",
            "入库数量": "quantity",
            "交易单价": "unit_price",
            "采购金额": "amount",
            "反推单价": "unit_price",
        },
    )

    con = sqlite3.connect(str(vault_db))
    rows = con.execute("SELECT column_key, scale_factor, group_id FROM numeric_scale").fetchall()
    con.close()
    scale_info = {k: (float(f), g) for k, f, g in rows}

    k_qty = scale_info["采购单:COL_02"][0]
    k_price = scale_info["采购单:COL_03"][0]
    k_amt = scale_info["采购单:COL_04"][0]
    k_div_price = scale_info["采购单:COL_05"][0]
    k_s2_qty = scale_info["入库单:COL_02"][0]

    # 不同独立缩放组系数互不相同
    assert k_qty != k_price
    assert k_qty != k_s2_qty
    # 派生公式列严格继承有效系数而非重新随机采样
    assert k_amt == pytest.approx(k_qty * k_price, abs=1e-6)
    assert k_div_price == pytest.approx(k_price, abs=1e-6)
    assert all(g is not None for _, (_, g) in scale_info.items())

    # 值视图中同组比例与 SUM 勾稽精确保持
    wb_v = openpyxl.load_workbook(str(res["values_view_path"]), data_only=True)
    v1 = wb_v["采购单"]
    assert v1.cell(2, 2).value / v1.cell(3, 2).value == pytest.approx(100 / 300, abs=1e-6)
    assert v1.cell(4, 2).value == pytest.approx(v1.cell(2, 2).value + v1.cell(3, 2).value, abs=1e-4)
    assert v1.cell(4, 4).value == pytest.approx(v1.cell(2, 4).value + v1.cell(3, 4).value, abs=1e-3)
    assert abs((v1.cell(2, 4).value / v1.cell(2, 2).value) - v1.cell(2, 5).value) < 1e-6

    v2 = wb_v["入库单"]
    assert v2.cell(4, 2).value == pytest.approx(v2.cell(2, 2).value + v2.cell(3, 2).value, abs=1e-4)

    # 通过 vault.db 逆缩放还原所有原子值（容差 1e-3）与表头
    restored_xlsx = tmp_path / "restored.xlsx"
    Restorer(vault_db).restore_file(res["values_view_path"], restored_xlsx, allow_values_view=True)
    wb_r = openpyxl.load_workbook(str(restored_xlsx), data_only=True)
    r1 = wb_r["采购单"]
    assert r1.cell(1, 2).value == "采购数量"
    assert r1.cell(2, 2).value == pytest.approx(100, abs=1e-3)
    assert r1.cell(2, 3).value == pytest.approx(20, abs=1e-3)
    assert r1.cell(2, 4).value == pytest.approx(2000, abs=1e-2)
    assert r1.cell(2, 5).value == pytest.approx(20, abs=1e-3)
    r2 = wb_r["入库单"]
    assert r2.cell(2, 2).value == pytest.approx(80, abs=1e-3)
    assert r2.cell(3, 2).value == pytest.approx(220, abs=1e-3)
