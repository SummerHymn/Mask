"""V0.5.1 打磨测试：复合比率公式并查集并组 + howtoread_llm 结构化 Prompt/公式骨架/反向泄密闸门 + Restorer 干跑预览与新增 Sheet 容错。"""

from __future__ import annotations

import os
import random
import sqlite3
import subprocess
import sys
from pathlib import Path

import openpyxl
import pytest

from core.pipeline import assign_scale_groups, desensitize_xlsx, scrub_guide_leaks
from core.restorer import Restorer

PROJECT_ROOT = Path(__file__).resolve().parent.parent
MAIN_SCRIPT = PROJECT_ROOT / "main.py"


def test_union_find_clusters_composite_ratio_atomic_columns(tmp_path: Path) -> None:
    src = tmp_path / "quality.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "供应商合格率"
    ws.append(["供应商", "品种", "总批次", "一次合格", "复检合格", "不合格", "合格率"])
    ws.append(["华康药业", "当归", "=D2+E2+F2", 10, 2, 3, "=(D2+E2)/C2"])
    ws.append(["恒生药业", "黄芪", "=D3+E3+F3", 18, 2, 0, "=(D3+E3)/C3"])
    ws.append(["测试药业", "麦冬", "=D4+E4+F4", 0, 0, 0, "=(D4+E4)/C4"])

    ws2 = wb.create_sheet("采购金额表")
    ws2.append(["供应商", "采购金额"])
    ws2.append(["华康药业", 5000])
    wb.save(str(src))

    # G 列为 KEEP 复合比率公式，仍应将 C/D/E/F 并入同一缩放组
    wb_chk = openpyxl.load_workbook(str(src), data_only=False)
    gmap = assign_scale_groups(wb_chk["供应商合格率"], [3, 4, 5, 6], {3, 7}, data_start_row=2)
    assert gmap[3] == gmap[4] == gmap[5] == gmap[6]

    out_xlsx = tmp_path / "masked.xlsx"
    vault_db = tmp_path / "vault.db"
    res = desensitize_xlsx(
        input_path=src,
        output_path=out_xlsx,
        vault_path=vault_db,
        audit_path=tmp_path / "audit.md",
        scale_factor=None,
        rng=random.Random(101),
        export_values_view=True,
        field_mapping={
            "供应商": "supplier",
            "品种": "drug_name",
            "总批次": "quantity",
            "一次合格": "quantity",
            "复检合格": "quantity",
            "不合格": "quantity",
            "合格率": "pass_rate",
            "采购金额": "amount",
        },
    )

    con = sqlite3.connect(str(vault_db))
    rows = con.execute("SELECT column_key, scale_factor, group_id FROM numeric_scale").fetchall()
    con.close()
    info = {k: (float(f), g) for k, f, g in rows}

    # Sheet 1 原子批次列共享同一系数与缩放组；Sheet 2 独立缩放
    k_c = info["供应商合格率:COL_03"][0]
    assert k_c == pytest.approx(info["供应商合格率:COL_04"][0], abs=1e-6)
    assert k_c == pytest.approx(info["供应商合格率:COL_05"][0], abs=1e-6)
    assert k_c == pytest.approx(info["供应商合格率:COL_06"][0], abs=1e-6)
    assert k_c != pytest.approx(info["采购金额表:COL_02"][0], abs=1e-6)

    # 值视图中复合比率公式精确成立，除零规范化为 NO_DATA
    wb_v = openpyxl.load_workbook(str(res["values_view_path"]), data_only=True)
    ws_v = wb_v["供应商合格率"]
    assert ws_v.cell(2, 7).value == pytest.approx(12 / 15, abs=1e-6)
    assert ws_v.cell(3, 7).value == pytest.approx(20 / 20, abs=1e-6)
    assert ws_v.cell(4, 7).value == "NO_DATA"

    # howtoread_llm.md 含执行指令 Prompt、去敏公式骨架、抽象语义角色、禁止操作，且 0 泄露
    guide_text = Path(str(res["howtoread_llm_path"])).read_text(encoding="utf-8")
    assert "执行指令" in guide_text
    assert "列级关系拓扑（已去敏）" in guide_text
    assert "语义角色" in guide_text
    assert "禁止操作" in guide_text
    assert "派生比率" in guide_text
    assert "COL_07" in guide_text
    assert "(COL_04+COL_05)/COL_03" in guide_text.replace(" ", "")
    for secret in ("华康药业", "恒生药业", "当归", "黄芪", "麦冬"):
        assert secret not in guide_text
    for factor, _ in info.values():
        assert str(round(factor, 4)) not in guide_text


def test_scrub_guide_leaks_redacts_secret_and_factor() -> None:
    text = "提示：勿提及华康药业，也不要泄露系数 1.7321。"
    cleaned, hits = scrub_guide_leaks(text, raw_values=["华康药业", "恒生药业"], scale_factors=[1.7321])
    assert hits == 2
    assert "华康药业" not in cleaned
    assert "1.7321" not in cleaned
    assert cleaned.count("[REDACTED]") == 2


def test_restorer_dry_run_new_sheet_compound_tokens_and_unknown_residual(tmp_path: Path) -> None:
    src = tmp_path / "base.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "采购明细"
    ws.append(["供应商", "品种", "数量"])
    ws.append(["华康药业", "当归", 100])
    wb.save(str(src))

    out_xlsx = tmp_path / "masked.xlsx"
    vault_db = tmp_path / "vault.db"
    res = desensitize_xlsx(
        input_path=src,
        output_path=out_xlsx,
        vault_path=vault_db,
        audit_path=tmp_path / "audit.md",
        scale_factor=2.0,
        export_values_view=True,
    )

    # 模拟 LLM 修改：插入新行 + 新建 Sheet + 拼接复合键 + 幻觉未知 Token SUP_999
    llm_xlsx = Path(str(res["values_view_path"]))
    wb_llm = openpyxl.load_workbook(str(llm_xlsx))
    ws_orig = wb_llm["采购明细"]
    tok_sup = str(ws_orig.cell(2, 1).value)
    tok_drug = str(ws_orig.cell(2, 2).value)
    ws_new = wb_llm.create_sheet("最佳供应商推荐")
    ws_new.append(["推荐结果"])
    ws_new.append([f"{tok_drug}-{tok_sup}-85.71%"])
    ws_new.append([f"{tok_drug}{tok_sup}"])
    ws_new.append(["异常代号 SUP_999"])
    wb_llm.save(str(llm_xlsx))

    restorer = Restorer(vault_db)
    preview_out = tmp_path / "should_not_exist.xlsx"
    dry_stats = restorer.restore_file(llm_xlsx, preview_out, dry_run=True, allow_values_view=True)
    assert dry_stats.dry_run is True
    assert not preview_out.exists()
    assert dry_stats.new_sheets == 1
    assert dry_stats.header_restorations == 3
    assert dry_stats.token_replacements >= 6
    assert dry_stats.unknown_tokens == 1

    # CLI --dry-run 验证（使用模拟 LLM 改名返回的文件，避免触发 *_values_for_llm.xlsx 防呆拦截）
    cli_llm_xlsx = tmp_path / "llm_edited_reply.xlsx"
    cli_llm_xlsx.write_bytes(llm_xlsx.read_bytes())
    env = os.environ.copy()
    env["PYTHONIOENCODING"] = "utf-8"
    proc = subprocess.run(
        [sys.executable, str(MAIN_SCRIPT), "restore", "--input", str(cli_llm_xlsx), "--vault", str(vault_db), "--dry-run"],
        cwd=str(PROJECT_ROOT),
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
        env=env,
        timeout=30,
    )
    assert proc.returncode == 0, proc.stderr
    assert "干跑预览" in proc.stdout
    assert "新增工作表：1 个" in proc.stdout
    assert "未识别残余 Token：1 处" in proc.stdout

    # 正式还原验证复合键与新增 Sheet
    real_out = tmp_path / "restored.xlsx"
    restorer.restore_file(llm_xlsx, real_out, dry_run=False, allow_values_view=True)
    wb_r = openpyxl.load_workbook(str(real_out), data_only=True)
    r_new = wb_r["最佳供应商推荐"]
    assert r_new.cell(2, 1).value == "当归-华康药业-85.71%"
    assert r_new.cell(3, 1).value == "当归华康药业"
    assert r_new.cell(4, 1).value == "异常代号 SUP_999"
