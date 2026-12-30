"""CLI IO 全流程测试：脱敏 -> 映射表保存 -> 逆脱敏（命令行模式 + 基础交互模式）。"""

from __future__ import annotations

import os
import subprocess
import sys
from pathlib import Path

import openpyxl
import pytest

PROJECT_ROOT = Path(__file__).resolve().parent.parent
MAIN_SCRIPT = PROJECT_ROOT / "main.py"


def _run_cli(args: list[str], stdin_text: str | None = None) -> subprocess.CompletedProcess[str]:
    env = os.environ.copy()
    env["PYTHONIOENCODING"] = "utf-8"
    return subprocess.run(
        [sys.executable, str(MAIN_SCRIPT), *args],
        cwd=str(PROJECT_ROOT),
        input=stdin_text,
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
        env=env,
        timeout=30,
    )


def _create_sample_xlsx(path: Path) -> Path:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "采购明细"
    ws.append(["采购员", "药材名称", "供应商", "采购数量", "采购金额"])
    ws.append(["张三", "当归", "某某中药饮片厂", 100, 2000])
    ws.append(["李四", "黄芪", "华康药业有限公司", 250, 5000])
    ws.append(["张三", "当归", "某某中药饮片厂", 50, 1000])
    wb.save(str(path))
    return path


def test_cli_mask_and_restore_roundtrip(tmp_path: Path) -> None:
    src = _create_sample_xlsx(tmp_path / "sample.xlsx")
    out_dir = tmp_path / "masked_out"

    res_mask = _run_cli(["mask", "--input", str(src), "--out-dir", str(out_dir), "--scale-factor", "1.5"])
    assert res_mask.returncode == 0, res_mask.stderr

    masked_xlsx = out_dir / "sample_masked.xlsx"
    values_xlsx = out_dir / "sample_masked_values_for_llm.xlsx"
    vault_db = out_dir / "vault.db"
    audit_md = out_dir / "audit_report.md"
    guide_md = out_dir / "howtoread_local.md"
    assert masked_xlsx.exists()
    assert values_xlsx.exists()
    assert vault_db.exists()
    assert audit_md.exists()
    assert guide_md.exists()

    # 检查脱敏表内无原始实体泄露
    wb_masked = openpyxl.load_workbook(str(values_xlsx), data_only=True)
    ws_masked = wb_masked.active
    flat_values = [str(cell.value) for row in ws_masked.iter_rows() for cell in row if cell.value is not None]
    joined = " ".join(flat_values)
    for raw in ("张三", "李四", "当归", "黄芪", "某某中药饮片厂", "华康药业有限公司"):
        assert raw not in joined

    # 生成模拟文本报告并执行批量逆脱敏（.xlsx + .md）
    tok_person = str(ws_masked.cell(2, 1).value)
    tok_drug = str(ws_masked.cell(2, 2).value)
    report_md = tmp_path / "analysis.md"
    report_md.write_text(f"结论：{tok_person} 采购了 {tok_drug}。", encoding="utf-8")

    restored_dir = tmp_path / "restored_out"
    res_restore = _run_cli(
        [
            "restore",
            "--input",
            str(masked_xlsx),
            str(report_md),
            "--vault",
            str(vault_db),
            "--out-dir",
            str(restored_dir),
        ]
    )
    assert res_restore.returncode == 0, res_restore.stderr

    restored_md = restored_dir / "analysis_restored.md"
    restored_xlsx = restored_dir / "sample_masked_restored.xlsx"
    assert restored_md.exists()
    assert restored_xlsx.exists()
    assert restored_md.read_text(encoding="utf-8") == "结论：张三 采购了 当归。"

    wb_restored = openpyxl.load_workbook(str(restored_xlsx), data_only=True)
    ws_restored = wb_restored.active
    assert [ws_restored.cell(1, c).value for c in range(1, 6)] == [
        "采购员",
        "药材名称",
        "供应商",
        "采购数量",
        "采购金额",
    ]
    assert ws_restored.cell(2, 1).value == "张三"
    assert ws_restored.cell(2, 2).value == "当归"
    assert ws_restored.cell(2, 3).value == "某某中药饮片厂"
    assert ws_restored.cell(2, 4).value == pytest.approx(100, abs=1e-3)
    assert ws_restored.cell(2, 5).value == pytest.approx(2000, abs=1e-3)


def test_cli_custom_output_and_vault_paths(tmp_path: Path) -> None:
    src = _create_sample_xlsx(tmp_path / "custom.xlsx")
    custom_out = tmp_path / "exports" / "masked_custom.xlsx"
    custom_vault = tmp_path / "secure" / "my_vault.db"

    res_mask = _run_cli(
        [
            "mask",
            "--input",
            str(src),
            "--output",
            str(custom_out),
            "--vault",
            str(custom_vault),
            "--no-values-view",
        ]
    )
    assert res_mask.returncode == 0, res_mask.stderr
    assert custom_out.exists()
    assert custom_vault.exists()
    assert not custom_out.with_name("masked_custom_values_for_llm.xlsx").exists()

    restored_file = tmp_path / "final" / "restored.xlsx"
    res_restore = _run_cli(
        [
            "restore",
            "--input",
            str(custom_out),
            "--vault",
            str(custom_vault),
            "--output",
            str(restored_file),
        ]
    )
    assert res_restore.returncode == 0, res_restore.stderr
    assert restored_file.exists()


def test_cli_error_handling(tmp_path: Path) -> None:
    # 1. 不存在的输入文件
    res1 = _run_cli(["mask", "--input", str(tmp_path / "missing.xlsx")])
    assert res1.returncode != 0
    assert "不存在" in res1.stderr

    # 2. 非 .xlsx 文件传入 mask
    txt = tmp_path / "notes.txt"
    txt.write_text("hello", encoding="utf-8")
    res2 = _run_cli(["mask", "--input", str(txt)])
    assert res2.returncode != 0
    assert ".xlsx" in res2.stderr

    # 3. 缺失 vault.db 传入 restore
    res3 = _run_cli(["restore", "--input", str(txt), "--vault", str(tmp_path / "no_vault.db")])
    assert res3.returncode != 0
    assert "vault.db" in res3.stderr

    # 4. 非法缩放系数
    src = _create_sample_xlsx(tmp_path / "bad_scale.xlsx")
    res4 = _run_cli(["mask", "--input", str(src), "--out-dir", str(tmp_path / "o"), "--scale-factor", "-2"])
    assert res4.returncode != 0
    assert "参数校验失败" in res4.stderr


def test_cli_interactive_wizard(tmp_path: Path) -> None:
    src = _create_sample_xlsx(tmp_path / "interactive.xlsx")
    out_dir = tmp_path / "wizard_out"
    vault_db = out_dir / "vault.db"
    values_xlsx = out_dir / "interactive_masked.xlsx"
    restored_xlsx = tmp_path / "wizard_restored.xlsx"

    # 模拟拖拽带引号的路径输入：1 脱敏 -> 2 还原 -> 0 退出
    stdin_script = "\n".join(
        [
            "1",
            f'"{src}"',
            f'"{out_dir}"',
            "",
            "",
            "2",
            f'"{values_xlsx}"',
            f'"{vault_db}"',
            f'"{restored_xlsx}"',
            "0",
            "",
        ]
    )
    res = _run_cli([], stdin_text=stdin_script)
    assert res.returncode == 0, res.stderr
    assert values_xlsx.exists()
    assert vault_db.exists()
    assert restored_xlsx.exists()

    wb = openpyxl.load_workbook(str(restored_xlsx), data_only=True)
    ws = wb.active
    assert ws.cell(2, 1).value == "张三"
    assert ws.cell(2, 4).value == pytest.approx(100, abs=1e-3)
