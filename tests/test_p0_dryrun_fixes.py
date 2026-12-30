"""针对 dryrun_baseline.md 三个 P0 问题的回归单元测试。"""

from __future__ import annotations

import random
from pathlib import Path

import openpyxl

from core.classifier import ColumnClassifier
from core.health_check import run_export_health_check
from core.pipeline import desensitize_xlsx
from core.summary_rows import _is_summary_label, detect_mid_summary_rows


def test_summary_label_cn_suffix_and_en_plurals():
    assert _is_summary_label("流动资产合计") is True
    assert _is_summary_label("现金流入小计") is True
    assert _is_summary_label("所有者权益（或股东权益）合计") is True
    assert _is_summary_label("资产合计、负债和所有者权益（或股东权益）总计") is True
    assert _is_summary_label("Totals") is True
    assert _is_summary_label("subtotals") is True
    assert _is_summary_label("Grand Totals:") is True
    assert _is_summary_label("Total") is True
    assert _is_summary_label("合计：") is True

    # 防误伤：公式、英文实体、校验提示、超长说明文字
    assert _is_summary_label('=IF(D43=H43,"","提示：资产总计不等")') is False
    assert _is_summary_label("Total Care Supplier") is False
    assert _is_summary_label("提示：资产总计与负债总计不等") is False
    assert _is_summary_label("本行用于说明各项明细在年末进行口径调整后的汇总" * 2) is False


def test_detect_mid_summary_rows_and_pipeline_integration(tmp_path: Path):
    in_path = tmp_path / "mid_summary.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "资产表"
    ws.append(["项目", "期初金额", "期末金额"])
    ws.append(["货币资金", 100, 120])
    ws.append(["应收账款", 200, 220])
    ws.append(["流动资产合计", 300, 340])
    ws.append(["固定资产", 500, 480])
    ws.append(["无形资产", 100, 90])
    ws.append(["Totals", 900, 910])
    wb.save(str(in_path))

    mid_rows = detect_mid_summary_rows(ws, data_start_row=2)
    assert mid_rows == [4, 7]

    out_path = tmp_path / "masked.xlsx"
    vault_path = tmp_path / "vault.db"
    audit_path = tmp_path / "audit.md"
    result = desensitize_xlsx(
        in_path,
        out_path,
        vault_path,
        audit_path,
        export_values_view=True,
        rng=random.Random(20261230),
    )
    assert result["summary_rows"]["资产表"] == [4, 7]
    summary_hc = next(item for item in result["health_checks"] if item["key"] == "summary_consistency")
    assert summary_hc["level"] == "GREEN"
    assert "2 行" in summary_hc["message"]
    assert "未检测到汇总行" not in summary_hc["message"]


def test_classifier_identifier_guards():
    clf = ColumnClassifier()

    # 敏感标识词 -> TOKENIZE
    for hdr, vals in [
        ("卡号", [60000001, 60000002, 60000003]),
        ("银行卡", [62220001, 62220002, 62220003]),
        ("账号", [100001, 100002, 100003]),
        ("员工编号", [3, 4, 5]),
        ("Order ID", [1, 2, 3]),
        ("Customer ID", [1, 3, 9]),
        ("Customer IDs", [1, 2, 3]),
        ("ID", [10, 20, 30]),
    ]:
        dec = clf.classify(1, hdr, vals)
        assert dec.action == "TOKENIZE", f"{hdr} expected TOKENIZE, got {dec}"

    # 结构/序号词 -> KEEP
    for hdr, vals in [
        ("行次", [1, 2, 3, 4]),
        ("序号", [1, 2, 3, 4]),
        ("版本", [1, 2, 2.1]),
        ("Version", [1, 2, 2.1]),
        ("STT", [10, 20, 30]),
    ]:
        dec = clf.classify(1, hdr, vals)
        assert dec.action == "KEEP", f"{hdr} expected KEEP, got {dec}"

    # 词边界不误伤
    dec_width = clf.classify(1, "Width", [12.5, 48.2, 19.7, 33.1])
    assert dec_width.action == "SCALE"
    dec_paid = clf.classify(1, "Paid", [120.5, 340.0, 99.8, 512.3])
    assert dec_paid.action == "SCALE"

    # 数值形态兜底：连续等差递增整数 -> KEEP + ID_SHAPE_GUARD
    dec_seq = clf.classify(1, "自定义流水", [1001, 1002, 1003, 1004, 1005])
    assert dec_seq.action == "KEEP"
    assert "ID_SHAPE_GUARD" in dec_seq.reason

    # 数值形态兜底：>=12 位定长纯数字串 -> TOKENIZE + ID_SHAPE_GUARD
    dec_card = clf.classify(1, "自定义代码", ["6222021234567890", "6222021234567891", "6222021234567892"])
    assert dec_card.action == "TOKENIZE"
    assert "ID_SHAPE_GUARD" in dec_card.reason


def test_pipeline_emits_id_shape_guard_warning(tmp_path: Path):
    in_path = tmp_path / "shape_guard.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Data"
    ws.append(["自定义列", "金额"])
    for i in range(1, 6):
        ws.append([1000 + i, round(123.45 * (i * 1.3), 2)])
    wb.save(str(in_path))

    result = desensitize_xlsx(
        in_path,
        tmp_path / "masked.xlsx",
        tmp_path / "vault.db",
        tmp_path / "audit.md",
        export_values_view=True,
        rng=random.Random(20261230),
    )
    assert any("ID_SHAPE_GUARD" in w for w in result["warnings"])
    wb_out = openpyxl.load_workbook(str(tmp_path / "masked_values_for_llm.xlsx"), data_only=True)
    ws_out = wb_out["Data"]
    # 第一列应被 KEEP（未被缩放）
    assert [ws_out.cell(r, 1).value for r in range(2, 7)] == [1001, 1002, 1003, 1004, 1005]


def test_header_above_kv_scrub_and_warning(tmp_path: Path):
    in_path = tmp_path / "header_above.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "报表"
    ws.append(["编制单位：示例科技有限公司", "91310115MA1K389901", None, None])
    ws.append(["纳税人识别号", None, "Employee Name", None])
    ws.append(["项目", "科目", "金额", "数量"])
    ws.append(["A", "S1", 100.5, 10])
    ws.append(["B", "S2", 200.5, 20])
    wb.save(str(in_path))

    out_path = tmp_path / "masked.xlsx"
    result = desensitize_xlsx(
        in_path,
        out_path,
        tmp_path / "vault.db",
        tmp_path / "audit.md",
        export_values_view=True,
        rng=random.Random(20261230),
    )

    wb_vals = openpyxl.load_workbook(str(tmp_path / "masked_values_for_llm.xlsx"), data_only=True)
    ws_v = wb_vals["报表"]
    assert "示例科技有限公司" not in str(ws_v.cell(1, 1).value)
    assert "91310115MA1K389901" not in str(ws_v.cell(1, 2).value)

    kv_warns = [w for w in result["warnings"] if "HEADER_ABOVE_KV_FOUND" in w]
    assert len(kv_warns) >= 2
    assert all("示例科技有限公司" not in w and "91310115MA1K389901" not in w for w in kv_warns)

    hygiene_hc = next(item for item in result["health_checks"] if item["key"] == "hygiene_check")
    assert hygiene_hc["level"] == "YELLOW"
    assert "表头上方" in hygiene_hc["message"]


def test_health_check_header_above_warning_standalone():
    items = run_export_health_check(
        values_view_path=None,
        summary_rows_by_sheet={},
        scale_groups={},
        warnings=["HEADER_ABOVE_KV_FOUND: Sheet1!R2C1 命中表头前 KV 标签 '纳税人识别号'"],
    )
    hygiene = next(item for item in items if item.key == "hygiene_check")
    assert hygiene.level == "YELLOW"
