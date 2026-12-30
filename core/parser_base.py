"""最小解析器契约（V0.4 Phase 1：仅定义 BaseParser 协议与 FastParser 单表默认实现）。"""

from __future__ import annotations

from abc import ABC, abstractmethod
from dataclasses import dataclass
from typing import List

import openpyxl


@dataclass
class TableIR:
    """单表标准表头的轻量中间表示。"""

    sheet_name: str
    headers: List[str]
    rows: List[List[object]]


class BaseParser(ABC):
    """表格解析器最小抽象契约。"""

    @abstractmethod
    def parse(self, file_path: str) -> TableIR:
        """解析输入表格文件并返回 TableIR。"""


class FastParser(BaseParser):
    """FAST 默认解析器：读取活动工作表、首行标准表头与数据行。"""

    def parse(self, file_path: str) -> TableIR:
        wb = openpyxl.load_workbook(file_path, data_only=False)
        try:
            ws = wb.active
            if ws is None:
                return TableIR(sheet_name="", headers=[], rows=[])

            all_rows = [list(row) for row in ws.iter_rows(values_only=True)]
            if not all_rows:
                return TableIR(sheet_name=ws.title, headers=[], rows=[])

            headers = ["" if cell is None else str(cell) for cell in all_rows[0]]
            data_rows = all_rows[1:]
            return TableIR(sheet_name=ws.title, headers=headers, rows=data_rows)
        finally:
            wb.close()
