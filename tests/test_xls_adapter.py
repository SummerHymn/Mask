"""core/xls_adapter.py 与 .xls 入口集成的单元测试（使用 mock 模拟 xlrd，兼容无 xlrd 环境）。"""

from __future__ import annotations

import datetime as _dt
import random
import sys
import types
from pathlib import Path

import openpyxl
import pytest

from core.pipeline import desensitize_xlsx
from core.xls_adapter import convert_xls_to_xlsx


class _FakeSheet:
    def __init__(self, name, cells, merged_cells=None, ncols_override=None, nrows_override=None):
        """cells: list[list[(ctype, value)]]"""
        self.name = name
        self._cells = cells
        self.nrows = nrows_override if nrows_override is not None else len(cells)
        raw_cols = max((len(r) for r in cells), default=0)
        self.ncols = ncols_override if ncols_override is not None else raw_cols
        self.merged_cells = merged_cells or []

    def row_types(self, r):
        if r >= len(self._cells):
            return [0] * self.ncols
        row = self._cells[r]
        return [c[0] for c in row] + [0] * max(0, self.ncols - len(row))

    def row_values(self, r):
        if r >= len(self._cells):
            return [""] * self.ncols
        row = self._cells[r]
        return [c[1] for c in row] + [""] * max(0, self.ncols - len(row))


class _FakeBook:
    def __init__(self, sheets, datemode=0):
        self._sheets = sheets
        self.datemode = datemode
        self.released = False

    def sheets(self):
        return self._sheets

    def release_resources(self):
        self.released = True


def _make_fake_xlrd(book_factory):
    mod = types.ModuleType("xlrd")
    mod.XL_CELL_EMPTY = 0
    mod.XL_CELL_TEXT = 1
    mod.XL_CELL_NUMBER = 2
    mod.XL_CELL_DATE = 3
    mod.XL_CELL_BOOLEAN = 4
    mod.XL_CELL_ERROR = 5
    mod.XL_CELL_BLANK = 6
    mod.error_text_from_code = {
        0x07: "#DIV/0!",
        0x0F: "#VALUE!",
        0x2A: "#N/A",
    }

    xldate_mod = types.ModuleType("xlrd.xldate")

    def _xldate_as_datetime(val, datemode):
        base = _dt.datetime(1899, 12, 30) if datemode == 0 else _dt.datetime(1904, 1, 1)
        return base + _dt.timedelta(days=float(val))

    xldate_mod.xldate_as_datetime = _xldate_as_datetime
    mod.xldate = xldate_mod

    def _open_workbook(path, formatting_info=False):
        return book_factory(path, formatting_info)

    mod.open_workbook = _open_workbook
    return mod


def test_convert_xls_date_bool_error_merged_and_trim(monkeypatch, tmp_path: Path):
    # 构造 4 行数据但声明 256 列脏边界 + 10 行尾随空行
    sheet = _FakeSheet(
        name="明细表",
        cells=[
            [(1, "标题"), (0, ""), (0, ""), (0, "")],
            [(1, "日期"), (1, "金额"), (1, "是否有效"), (1, "异常")],
            [(3, 45658.0), (2, 1234.5), (4, 1), (5, 0x07)],  # 2025-01-01
            [(3, 45659.5), (2, 6789.0), (4, 0), (5, 0x2A)],  # 2025-01-02 12:00:00
            [(0, ""), (0, ""), (0, ""), (0, "")],
        ],
        # xlrd 0-based 半开区间: 第 0 行 0..4 列 -> openpyxl A1:D1
        # 以及超出有效边界的合并区域（应被忽略）
        merged_cells=[(0, 1, 0, 4), (0, 1, 200, 205)],
        ncols_override=256,
        nrows_override=15,
    )
    fake_book = _FakeBook([sheet], datemode=0)
    fake_xlrd = _make_fake_xlrd(lambda p, fi: fake_book)
    monkeypatch.setitem(sys.modules, "xlrd", fake_xlrd)

    out_xlsx = tmp_path / "converted.xlsx"
    meta = convert_xls_to_xlsx(tmp_path / "dummy.xls", out_xlsx)

    assert fake_book.released is True
    assert meta["sheet_count"] == 1
    st = meta["sheets"][0]
    assert st["raw_rows"] == 15
    assert st["raw_cols"] == 256
    assert st["trimmed_rows"] == 4
    assert st["trimmed_cols"] == 4
    assert st["merged_count"] == 1

    wb = openpyxl.load_workbook(str(out_xlsx))
    assert wb.sheetnames == ["明细表"]
    ws = wb["明细表"]
    assert ws.max_row == 4
    assert ws.max_column == 4

    # 日期还原，非裸浮点数（openpyxl 读回 xlsx 会将纯 date 规范化为 midnight datetime）
    d1 = ws.cell(3, 1).value
    d2 = ws.cell(4, 1).value
    assert isinstance(d1, _dt.date) and not isinstance(d1, (int, float))
    assert d1.date() == _dt.date(2025, 1, 1)
    assert isinstance(d2, _dt.datetime)
    assert d2 == _dt.datetime(2025, 1, 2, 12, 0, 0)

    # 布尔与错误值还原
    assert ws.cell(3, 3).value is True
    assert ws.cell(4, 3).value is False
    assert ws.cell(3, 4).value == "#DIV/0!"
    assert ws.cell(4, 4).value == "#N/A"

    # 合并单元格 0-based 半开 -> 1-based 闭区间
    assert "A1:D1" in {str(r) for r in ws.merged_cells.ranges}
    wb.close()


def test_pipeline_xls_warning_and_temp_cleanup(monkeypatch, tmp_path: Path):
    sheet = _FakeSheet(
        name="Sheet1",
        cells=[
            [(1, "供应商"), (1, "金额"), (1, "日期")],
            [(1, "测试公司A"), (2, 100.0), (3, 45657.0)],
            [(1, "测试公司B"), (2, 200.0), (3, 45658.0)],
            [(1, "测试公司C"), (2, 300.0), (3, 45659.0)],
        ],
    )
    fake_book = _FakeBook([sheet], datemode=0)
    fake_xlrd = _make_fake_xlrd(lambda p, fi: fake_book)
    monkeypatch.setitem(sys.modules, "xlrd", fake_xlrd)

    created_tmp_dirs = []
    real_tmpdir = __import__("tempfile").TemporaryDirectory

    class _TrackingTmpDir:
        def __init__(self, *args, **kwargs):
            self._inner = real_tmpdir(*args, **kwargs)
            self.name = self._inner.name
            created_tmp_dirs.append(Path(self.name))

        def cleanup(self):
            return self._inner.cleanup()

    monkeypatch.setattr("core.pipeline.tempfile.TemporaryDirectory", _TrackingTmpDir)

    xls_in = tmp_path / "legacy_input.xls"
    xls_in.write_bytes(b"mock")
    out_xlsx = tmp_path / "masked.xlsx"

    result = desensitize_xlsx(
        xls_in,
        out_xlsx,
        tmp_path / "vault.db",
        tmp_path / "audit.md",
        export_values_view=True,
        rng=random.Random(20261230),
    )

    assert any("XLS_VALUES_ONLY_CONVERTED" in w for w in result["warnings"])
    assert Path(result["output_path"]).suffix == ".xlsx"
    assert Path(result["output_path"]).exists()
    assert Path(result["values_view_path"]).exists()
    assert Path(result["audit_path"]).exists()
    assert Path(result["howtoread_path"]).exists()
    assert Path(result["howtoread_llm_path"]).exists()
    assert len(result["health_checks"]) == 3
    assert len(created_tmp_dirs) == 1
    assert not created_tmp_dirs[0].exists()


def test_pipeline_xls_cleanup_on_failure(monkeypatch, tmp_path: Path):
    # 模拟 load_workbook 读取转换后的临时 xlsx 失败，验证临时目录仍被清理
    empty_sheet = _FakeSheet(name="Empty", cells=[])
    fake_book = _FakeBook([empty_sheet], datemode=0)
    fake_xlrd = _make_fake_xlrd(lambda p, fi: fake_book)
    monkeypatch.setitem(sys.modules, "xlrd", fake_xlrd)

    def _boom(*args, **kwargs):
        raise RuntimeError("simulated load failure")

    monkeypatch.setattr("core.pipeline.openpyxl.load_workbook", _boom)

    created_tmp_dirs = []
    real_tmpdir = __import__("tempfile").TemporaryDirectory

    class _TrackingTmpDir:
        def __init__(self, *args, **kwargs):
            self._inner = real_tmpdir(*args, **kwargs)
            self.name = self._inner.name
            created_tmp_dirs.append(Path(self.name))

        def cleanup(self):
            return self._inner.cleanup()

    monkeypatch.setattr("core.pipeline.tempfile.TemporaryDirectory", _TrackingTmpDir)

    xls_in = tmp_path / "empty.xls"
    xls_in.write_bytes(b"mock")
    with pytest.raises(RuntimeError, match="simulated load failure"):
        desensitize_xlsx(
            xls_in,
            tmp_path / "masked.xlsx",
            tmp_path / "vault.db",
            tmp_path / "audit.md",
            export_values_view=True,
        )

    assert len(created_tmp_dirs) == 1
    assert not created_tmp_dirs[0].exists()
