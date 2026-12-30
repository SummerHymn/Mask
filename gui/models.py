"""GUI 纯数据契约：DTO、枚举、受控异常与任务事件。

本模块只依赖标准库，不导入 Tk、core、openpyxl 或其它 gui 模块。
"""

from dataclasses import dataclass
from enum import Enum
from pathlib import Path
from typing import Callable, Union

__all__ = [
    "GuiError",
    "ValidationError",
    "ServiceError",
    "JobKind",
    "MaskRequest",
    "HealthLight",
    "MaskOutcome",
    "RestoreRequest",
    "RestoreFileRow",
    "RestoreTotals",
    "RestoreOutcome",
    "RestorePrefill",
    "JobSucceeded",
    "JobFailed",
    "JobEvent",
    "SubmitFn",
]


class GuiError(Exception):
    """GUI 受控错误基类；str(exc) 必须是可直接展示给用户的安全中文文案。"""


class ValidationError(GuiError):
    """提交前的本地校验失败；由视图捕获并 warning 提示，不进入后台任务。"""


class ServiceError(GuiError):
    """服务层执行失败；已翻译为安全文案，可作为 JobFailed.message 展示。"""


class JobKind(str, Enum):
    MASK = "mask"
    RESTORE_PREVIEW = "restore_preview"
    RESTORE_WRITE = "restore_write"


@dataclass(frozen=True)
class MaskRequest:
    input_path: Path
    output_dir: Path
    vault_path: Path
    selected_sheets: tuple[str, ...]
    export_values_view: bool = True
    multi_group_random: bool = True
    fixed_scale_factor: float | None = None
    include_column_meaning: bool = False
    round_ratios: int | None = None


@dataclass(frozen=True)
class HealthLight:
    key: str
    name: str
    level: str          # "GREEN" | "YELLOW" | "RED"；未知值保留原样，由控件兜底中性色
    message: str


@dataclass(frozen=True)
class MaskOutcome:
    output_path: Path
    values_view_path: Path | None
    audit_path: Path
    howtoread_local_path: Path
    howtoread_llm_path: Path
    output_dir: Path
    vault_path: Path
    columns: int
    fuzzy_alert_count: int
    warning_count: int
    unresolved_formula_count: int
    health_checks: tuple[HealthLight, ...]


@dataclass(frozen=True)
class RestoreRequest:
    input_paths: tuple[Path, ...]
    vault_path: Path
    output_dir: Path | None = None
    restore_numbers: bool = True
    dry_run: bool = False


@dataclass(frozen=True)
class RestoreFileRow:
    input_path: Path
    output_path: Path
    new_sheets: int
    header_restorations: int
    token_replacements: int
    numeric_restorations: int
    unknown_tokens: int


@dataclass(frozen=True)
class RestoreTotals:
    new_sheets: int = 0
    header_restorations: int = 0
    token_replacements: int = 0
    numeric_restorations: int = 0
    unknown_tokens: int = 0


@dataclass(frozen=True)
class RestoreOutcome:
    dry_run: bool
    files: tuple[RestoreFileRow, ...]
    totals: RestoreTotals


@dataclass(frozen=True)
class RestorePrefill:
    vault_path: Path
    output_dir: Path | None = None


@dataclass(frozen=True)
class JobSucceeded:
    job_id: int
    kind: JobKind
    payload: object      # MASK → MaskOutcome；RESTORE_PREVIEW/RESTORE_WRITE → RestoreOutcome


@dataclass(frozen=True)
class JobFailed:
    job_id: int
    kind: JobKind
    message: str         # 可直接展示的安全中文
    error_type: str      # 仅异常类名，如 "PermissionError"；不含异常原文


JobEvent = Union[JobSucceeded, JobFailed]

# 视图提交后台任务的回调：返回 True 表示已被接受；False 表示当前已有任务（忙），调用方应撤销自己的运行态。
SubmitFn = Callable[[JobKind, Callable[[], object]], bool]
