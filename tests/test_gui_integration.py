"""真实 V0.5.2 core 经 GuiService 的闭环集成测试：脱敏 → 干跑预览 → 正式还原。

只用 Test01.xlsx 与 tmp_path；不读取或打印单元格原值、映射或缩放系数；
不使用 origin01.xlsx / output* / Testspace。断言只看路径存在性、字段类型与统计计数。
"""

import sys
from dataclasses import fields
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from gui.models import (
    HealthLight,
    MaskOutcome,
    MaskRequest,
    RestoreFileRow,
    RestoreOutcome,
    RestoreRequest,
    RestoreTotals,
)
from gui.services import GuiService

PROJECT_ROOT = Path(__file__).resolve().parent.parent
TEST01 = PROJECT_ROOT / "Test01.xlsx"

_COUNT_FIELDS = (
    "new_sheets",
    "header_restorations",
    "token_replacements",
    "numeric_restorations",
    "unknown_tokens",
)


def test_mask_then_dry_run_preview_then_real_restore_round_trip(tmp_path: Path) -> None:
    service = GuiService()

    # 1) 只读元数据发现工作表（不硬编码名称/计数）
    sheets = service.discover_sheet_names(TEST01)
    assert isinstance(sheets, tuple) and len(sheets) >= 1
    assert all(isinstance(name, str) and name.strip() != "" for name in sheets)

    # 2) 真实脱敏：全选实际工作表、值视图开、多组随机、比率舍入 3 位
    out_dir = tmp_path / "masked"
    vault_path = out_dir / "vault.db"
    request = MaskRequest(
        input_path=TEST01,
        output_dir=out_dir,
        vault_path=vault_path,
        selected_sheets=sheets,
        export_values_view=True,
        multi_group_random=True,
        fixed_scale_factor=None,
        include_column_meaning=False,
        round_ratios=3,
    )
    service.validate_mask_request(request)
    assert not out_dir.exists()  # 校验不创建目录

    outcome = service.run_mask(request)
    assert isinstance(outcome, MaskOutcome)
    assert outcome.output_path == out_dir / f"{TEST01.stem}_masked.xlsx"
    assert outcome.values_view_path == out_dir / f"{TEST01.stem}_masked_values_for_llm.xlsx"
    assert outcome.audit_path == out_dir / "audit_report.md"
    assert outcome.howtoread_local_path == out_dir / "howtoread_local.md"
    assert outcome.howtoread_llm_path == out_dir / "howtoread_llm.md"
    assert outcome.output_dir == out_dir
    assert outcome.vault_path == vault_path

    for path in (
        outcome.output_path,
        outcome.values_view_path,
        outcome.audit_path,
        outcome.howtoread_local_path,
        outcome.howtoread_llm_path,
        outcome.vault_path,
        outcome.output_dir,
    ):
        assert isinstance(path, Path)
        assert path.exists()
    for path in (
        outcome.output_path,
        outcome.values_view_path,
        outcome.audit_path,
        outcome.howtoread_local_path,
        outcome.howtoread_llm_path,
        outcome.vault_path,
    ):
        assert path.is_file() and path.parent == out_dir

    # planned_mask_outputs 与 core 实际产物一致（顺序：vault、公式版、值视图、审计、本地指引、LLM 指引）
    planned = service.planned_mask_outputs(request)
    assert planned == (
        vault_path,
        outcome.output_path,
        outcome.values_view_path,
        outcome.audit_path,
        outcome.howtoread_local_path,
        outcome.howtoread_llm_path,
    )
    assert all(p.exists() for p in planned)

    # 摘要计数：不硬编码具体数值，只做类型/下界与动态列表完整性断言
    assert isinstance(outcome.columns, int) and outcome.columns >= 1
    assert isinstance(outcome.fuzzy_alert_count, int) and outcome.fuzzy_alert_count >= 0
    assert isinstance(outcome.warning_count, int) and outcome.warning_count >= 0
    assert isinstance(outcome.unresolved_formula_count, int) and outcome.unresolved_formula_count >= 0
    assert isinstance(outcome.health_checks, tuple) and len(outcome.health_checks) >= 1
    for item in outcome.health_checks:
        assert isinstance(item, HealthLight)
        for attr in ("key", "name", "level", "message"):
            value = getattr(item, attr)
            assert isinstance(value, str) and value.strip() != ""

    # 3) 对脱敏产物（公式保留版 masked.xlsx）做真实干跑预览：不写盘、不建输出目录
    masked_input = outcome.output_path
    assert masked_input is not None
    restored_dir = tmp_path / "restored"
    preview_request = RestoreRequest(
        input_paths=(masked_input,),
        vault_path=outcome.vault_path,
        output_dir=restored_dir,
        dry_run=True,
    )
    service.validate_restore_request(preview_request)
    assert not restored_dir.exists()

    preview = service.run_restore(preview_request)
    assert isinstance(preview, RestoreOutcome)
    assert preview.dry_run is True
    assert isinstance(preview.files, tuple) and len(preview.files) == 1
    preview_row = preview.files[0]
    assert isinstance(preview_row, RestoreFileRow)
    assert preview_row.input_path == masked_input
    expected_output = restored_dir / f"{masked_input.stem}_restored{masked_input.suffix}"
    assert preview_row.output_path == expected_output
    assert service.planned_restore_outputs(preview_request) == (expected_output,)
    for name in _COUNT_FIELDS:
        value = getattr(preview_row, name)
        assert isinstance(value, int) and value >= 0
    assert isinstance(preview.totals, RestoreTotals)
    assert preview.totals == RestoreTotals(
        new_sheets=preview_row.new_sheets,
        header_restorations=preview_row.header_restorations,
        token_replacements=preview_row.token_replacements,
        numeric_restorations=preview_row.numeric_restorations,
        unknown_tokens=preview_row.unknown_tokens,
    )
    # 脱敏产物确实含有可还原内容（计数非全零），但不断言具体数值
    assert (
        preview_row.header_restorations
        + preview_row.token_replacements
        + preview_row.numeric_restorations
    ) > 0
    assert preview_row.unknown_tokens == preview.totals.unknown_tokens
    # 干跑预览未创建输出目录，也未写出目标文件
    assert not restored_dir.exists()
    assert not expected_output.exists()

    # 4) 正式还原写入：输出存在、totals 等于明细逐项和、unknown_tokens 可读
    write_request = RestoreRequest(
        input_paths=(masked_input,),
        vault_path=outcome.vault_path,
        output_dir=restored_dir,
        dry_run=False,
    )
    service.validate_restore_request(write_request)
    written = service.run_restore(write_request)
    assert isinstance(written, RestoreOutcome)
    assert written.dry_run is False
    assert isinstance(written.files, tuple) and len(written.files) == 1
    written_row = written.files[0]
    assert isinstance(written_row, RestoreFileRow)
    assert written_row.input_path == masked_input
    assert written_row.output_path == expected_output
    assert written_row.output_path != masked_input
    assert restored_dir.is_dir()
    assert written_row.output_path.exists() and written_row.output_path.is_file()
    assert written_row.output_path.stat().st_size > 0
    for name in _COUNT_FIELDS:
        row_value = getattr(written_row, name)
        total_value = getattr(written.totals, name)
        assert isinstance(row_value, int) and row_value >= 0
        assert isinstance(total_value, int) and total_value >= 0
        assert total_value == sum(getattr(row, name) for row in written.files)
        assert total_value == row_value  # 单文件：合计等于该行
    assert written.totals.unknown_tokens == preview.totals.unknown_tokens
    assert written.totals == preview.totals  # 同一脱敏产物：干跑统计与正式写入统计一致
    assert isinstance(written.totals.unknown_tokens, int)
    assert [f.name for f in fields(RestoreFileRow)] == [
        "input_path",
        "output_path",
        *(
            "new_sheets",
            "header_restorations",
            "token_replacements",
            "numeric_restorations",
            "unknown_tokens",
        ),
    ]


def test_mask_fixed_factor_with_subset_of_sheets_and_no_values_view(tmp_path: Path) -> None:
    """固定系数 + 仅选部分实际工作表 + 不导出值视图 的真实 core 路径。"""
    service = GuiService()
    sheets = service.discover_sheet_names(TEST01)
    assert sheets, "Test01.xlsx 应至少包含 1 个工作表"
    selected = sheets[:1]

    out_dir = tmp_path / "masked_fixed"
    request = MaskRequest(
        input_path=TEST01,
        output_dir=out_dir,
        vault_path=out_dir / "vault.db",
        selected_sheets=selected,
        export_values_view=False,
        multi_group_random=False,
        fixed_scale_factor=1.37,
        include_column_meaning=False,
        round_ratios=2,
    )
    outcome = service.run_mask(request)
    assert isinstance(outcome, MaskOutcome)
    assert outcome.values_view_path is None
    assert outcome.output_path.exists() and outcome.output_path.is_file()
    assert outcome.audit_path.exists()
    assert outcome.howtoread_local_path.exists()
    assert outcome.howtoread_llm_path.exists()
    assert outcome.vault_path.exists()
    assert outcome.columns >= 1
    assert isinstance(outcome.health_checks, tuple) and len(outcome.health_checks) >= 1
    assert all(isinstance(item, HealthLight) for item in outcome.health_checks)
    planned = service.planned_mask_outputs(request)
    assert len(planned) == 5  # 值视图关闭时不列入规划
    assert all(p.exists() for p in planned)
    assert outcome.output_path == out_dir / f"{TEST01.stem}_masked.xlsx"
