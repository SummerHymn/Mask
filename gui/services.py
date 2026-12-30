"""GUI 服务边界：路径清洗、请求校验、输出规划与 core 调用/结果映射。

本模块是 GUI 中唯一允许导入 core 门面与 openpyxl 的位置；视图只消费
gui.models 的 DTO 与受控异常，不直接接触 core。错误文案全部为受控中文，
不拼接原始异常消息、单元格原值、映射或缩放系数。
"""

import math
import os
from pathlib import Path

import openpyxl

from core.pipeline import desensitize_xlsx
from core.restorer import Restorer
from gui.models import (
    HealthLight,
    MaskOutcome,
    MaskRequest,
    RestoreFileRow,
    RestoreOutcome,
    RestoreRequest,
    RestoreTotals,
    ServiceError,
    ValidationError,
)

__all__ = ["GuiService"]

# ---- 受控文案（V2 §4.2.1 / §4.2.3 / §4.2.7） ---------------------------------
_MSG_NO_SHEETS = "请至少勾选 1 个工作表"
_MSG_BAD_FACTOR = "固定缩放系数必须是大于 0 的有限数字"
_MSG_RANDOM_WITH_FACTOR = "已开启多组随机缩放时不能同时指定固定缩放系数，请将固定缩放系数留空。"
_MSG_BAD_ROUND_RATIOS = "比率舍入档位仅支持 2、3、4 位小数，或关闭该选项。"
_MSG_EXCEL_UNREADABLE = "无法读取该 Excel 文件，请确认它是有效的 .xlsx 且未被其他程序独占。"
_MSG_CORE_CONTRACT = "核心返回格式与界面预期不一致，请确认核心版本为 V0.5.2。"
_MSG_PERMISSION = "文件被占用或没有访问权限，请关闭相关程序后重试。"
_MSG_FILE_NOT_FOUND = "找不到所选文件或目录，请检查路径后重试。"
_MSG_NOT_UTF8 = "待还原的文本文件不是 UTF-8 编码，暂不支持还原。"
_MSG_BAD_VALUE = "处理失败：输入文件结构不受支持，或所选选项与文件不匹配（例如工作表不存在、表头无法识别）。"
_MSG_UNEXPECTED = "处理失败（{error_type}）。请确认文件完整、未被其他程序占用后重试。"

_RESTORE_SUFFIXES = frozenset({".xlsx", ".md", ".txt", ".csv"})


# ---- 私有辅助 ---------------------------------------------------------------
def _path_or_validation_error(value: object, message: str) -> Path:
    """把请求中的路径字段规整为 Path；无法规整（空、非路径）时只抛 ValidationError。"""
    if isinstance(value, Path):
        path = value
    elif isinstance(value, str):
        if value.strip() == "":
            raise ValidationError(message)
        try:
            path = Path(value)
        except (TypeError, ValueError, OSError):
            raise ValidationError(message) from None
    else:
        raise ValidationError(message)
    if str(path).strip() == "":
        raise ValidationError(message)
    return path


def _is_file(path: Path) -> bool:
    try:
        return path.is_file()
    except (OSError, ValueError):
        return False


def _exists(path: Path) -> bool:
    try:
        return path.exists()
    except (OSError, ValueError):
        return False


def _path_key(path: Path) -> str:
    """按 V2 §4.2.5 归一后比较路径（Windows 大小写不敏感）。"""
    return os.path.normcase(os.path.abspath(str(path)))


def _planned_mask_paths(
    request: MaskRequest,
) -> tuple[Path, Path | None, Path, Path, Path]:
    """脱敏产物规划（服务层唯一来源）：返回 output / values_view / audit / local / llm。"""
    input_path = Path(request.input_path)
    output_dir = Path(request.output_dir)
    stem = input_path.stem
    output_path = output_dir / f"{stem}_masked.xlsx"
    values_view_path = (
        output_dir / f"{stem}_masked_values_for_llm.xlsx"
        if request.export_values_view
        else None
    )
    audit_path = output_dir / "audit_report.md"
    howtoread_local_path = output_dir / "howtoread_local.md"
    howtoread_llm_path = output_dir / "howtoread_llm.md"
    return output_path, values_view_path, audit_path, howtoread_local_path, howtoread_llm_path


class GuiService:
    """无状态服务门面；App 启动时创建一个并注入两个视图。"""

    # ---- 路径与输入清洗 -----------------------------------------------------
    def clean_path(self, raw: str) -> str:
        """去掉首尾空白与成对单/双引号，循环直到稳定；不做文件系统访问。"""
        text = raw.strip()
        while len(text) >= 2 and text[0] == text[-1] and text[0] in ('"', "'"):
            text = text[1:-1].strip()
        return text

    def suggest_output_dir(self, input_path: Path) -> Path:
        p = Path(input_path)
        return p.parent / f"output_{p.stem}"

    def suggest_vault_path(self, output_dir: Path) -> Path:
        return Path(output_dir) / "vault.db"

    def discover_sheet_names(self, input_path: Path | str) -> tuple[str, ...]:
        """只读工作簿元数据：仅取 sheetnames 后立即 close，不访问任何单元格/工作表内容。"""
        path = Path(input_path)
        if not _is_file(path):
            raise ValidationError("待脱敏表格不存在或不是普通文件，请检查路径。")
        if path.suffix.lower() != ".xlsx":
            raise ValidationError("待脱敏表格仅支持 .xlsx 格式。")
        workbook = None
        try:
            workbook = openpyxl.load_workbook(str(path), read_only=True, data_only=True)
            return tuple(workbook.sheetnames)
        except Exception:
            raise ServiceError(_MSG_EXCEL_UNREADABLE) from None
        finally:
            if workbook is not None:
                try:
                    workbook.close()
                except Exception:
                    pass

    # ---- 脱敏：规划 / 校验 / 执行 -------------------------------------------
    def planned_mask_outputs(self, request: MaskRequest) -> tuple[Path, ...]:
        """返回所有可能被写入的路径：vault、公式版、[值视图]、审计、本地指引、LLM 指引。"""
        (
            output_path,
            values_view_path,
            audit_path,
            howtoread_local_path,
            howtoread_llm_path,
        ) = _planned_mask_paths(request)
        paths: list[Path] = [Path(request.vault_path), output_path]
        if values_view_path is not None:
            paths.append(values_view_path)
        paths.extend([audit_path, howtoread_local_path, howtoread_llm_path])
        return tuple(paths)

    def validate_mask_request(self, request: MaskRequest) -> None:
        """提交前的本地校验；不写文件、不建目录、不触碰 core，只抛 ValidationError。"""
        input_path = _path_or_validation_error(request.input_path, "请选择待脱敏表格路径。")
        if not _is_file(input_path):
            raise ValidationError("待脱敏表格不存在或不是普通文件，请检查路径。")
        if input_path.suffix.lower() != ".xlsx":
            raise ValidationError("待脱敏表格仅支持 .xlsx 格式。")

        output_dir = _path_or_validation_error(request.output_dir, "请选择输出目录。")
        if _exists(output_dir) and not output_dir.is_dir():
            raise ValidationError("输出目录路径已存在同名文件，请更换输出目录。")

        vault_path = _path_or_validation_error(request.vault_path, "请选择映射表保存位置。")
        if _exists(vault_path) and not vault_path.is_file():
            raise ValidationError("映射表保存位置已存在且不是普通文件，请更换映射表文件名。")

        sheets = request.selected_sheets
        if sheets is None or (isinstance(sheets, (tuple, list)) and len(sheets) == 0):
            raise ValidationError(_MSG_NO_SHEETS)
        if not isinstance(sheets, tuple):
            raise ValidationError("工作表选择格式无效，请重新加载工作表。")
        seen_sheets: set[str] = set()
        for name in sheets:
            if not isinstance(name, str) or name.strip() == "":
                raise ValidationError("工作表名称无效，请重新加载工作表。")
            if name in seen_sheets:
                raise ValidationError("工作表选择中存在重复项，请重新勾选。")
            seen_sheets.add(name)

        factor = request.fixed_scale_factor
        if request.multi_group_random:
            if factor is not None:
                raise ValidationError(_MSG_RANDOM_WITH_FACTOR)
        else:
            if isinstance(factor, bool) or not isinstance(factor, (int, float)):
                raise ValidationError(_MSG_BAD_FACTOR)
            try:
                numeric_factor = float(factor)
            except (OverflowError, ValueError):
                raise ValidationError(_MSG_BAD_FACTOR) from None
            if not math.isfinite(numeric_factor) or numeric_factor <= 0:
                raise ValidationError(_MSG_BAD_FACTOR)

        round_ratios = request.round_ratios
        if round_ratios is not None:
            if (
                isinstance(round_ratios, bool)
                or not isinstance(round_ratios, int)
                or round_ratios not in (2, 3, 4)
            ):
                raise ValidationError(_MSG_BAD_ROUND_RATIOS)

    def run_mask(self, request: MaskRequest) -> MaskOutcome:
        """校验后调用 core 脱敏并映射为 MaskOutcome；所有异常翻译为受控 ServiceError。"""
        self.validate_mask_request(request)
        (
            output_path,
            _values_view_path,
            audit_path,
            howtoread_local_path,
            _howtoread_llm_path,
        ) = _planned_mask_paths(request)
        scale_factor: float | None = None
        if not request.multi_group_random:
            scale_factor = float(request.fixed_scale_factor)

        try:
            result = desensitize_xlsx(
                input_path=request.input_path,
                output_path=output_path,
                vault_path=request.vault_path,
                audit_path=audit_path,
                howtoread_path=howtoread_local_path,
                scale_factor=scale_factor,
                include_column_meaning=request.include_column_meaning,
                export_values_view=request.export_values_view,
                # field_mapping / rng 不传，保持 core 默认
                multi_group_scaling=request.multi_group_random,
                include_sheets=list(request.selected_sheets),
                round_ratios=request.round_ratios,
            )
        except (ValidationError, ServiceError):
            raise
        except PermissionError:
            raise ServiceError(_MSG_PERMISSION) from None
        except FileNotFoundError:
            raise ServiceError(_MSG_FILE_NOT_FOUND) from None
        except UnicodeDecodeError:
            # UnicodeDecodeError 是 ValueError 的子类，必须先捕获。
            raise ServiceError(_MSG_NOT_UTF8) from None
        except ValueError:
            raise ServiceError(_MSG_BAD_VALUE) from None
        except Exception as exc:
            raise ServiceError(_MSG_UNEXPECTED.format(error_type=type(exc).__name__)) from None

        try:
            return self._to_mask_outcome(request, result)
        except (AttributeError, KeyError, TypeError, ValueError, OverflowError):
            raise ServiceError(_MSG_CORE_CONTRACT) from None

    @staticmethod
    def _to_mask_outcome(request: MaskRequest, result: dict) -> MaskOutcome:
        """把 core 返回的 dict 映射为 MaskOutcome；warnings 只计数，不保留原文。"""
        health_checks = tuple(
            HealthLight(
                key=str(item["key"]),
                name=str(item["name"]),
                level=str(item["level"]),
                message=str(item["message"]),
            )
            for item in result["health_checks"]
        )
        raw_values_view = result["values_view_path"]
        return MaskOutcome(
            output_path=Path(result["output_path"]),
            values_view_path=Path(raw_values_view) if raw_values_view is not None else None,
            audit_path=Path(result["audit_path"]),
            howtoread_local_path=Path(result["howtoread_path"]),
            howtoread_llm_path=Path(result["howtoread_llm_path"]),
            output_dir=Path(request.output_dir),
            vault_path=request.vault_path,
            columns=int(result["columns"]),
            fuzzy_alert_count=int(result["fuzzy_alerts"]),
            warning_count=len(result["warnings"]),
            unresolved_formula_count=int(result["unresolved_formula_count"]),
            health_checks=health_checks,
        )

    # ---- 还原：规划 / 校验 / 执行 -------------------------------------------
    def planned_restore_outputs(self, request: RestoreRequest) -> tuple[Path, ...]:
        """计划输出路径（保持输入顺序）：output_dir 为 None 时写到各源文件同目录。"""
        out_dir = Path(request.output_dir) if request.output_dir is not None else None
        planned: list[Path] = []
        for raw in request.input_paths:
            src = Path(raw)
            name = f"{src.stem}_restored{src.suffix}"
            planned.append(src.with_name(name) if out_dir is None else out_dir / name)
        return tuple(planned)

    def validate_restore_request(self, request: RestoreRequest) -> None:
        """提交前的本地校验；不写文件、不建目录、不打开 vault.db，只抛 ValidationError。"""
        raw_inputs = request.input_paths
        if raw_inputs is None or isinstance(raw_inputs, (str, bytes, Path)):
            raise ValidationError("请至少添加 1 个待还原文件。")
        try:
            raw_list = list(raw_inputs)
        except TypeError:
            raise ValidationError("请至少添加 1 个待还原文件。") from None
        if not raw_list:
            raise ValidationError("请至少添加 1 个待还原文件。")

        inputs: list[Path] = []
        for raw in raw_list:
            path = _path_or_validation_error(raw, "待还原文件路径无效，请重新添加。")
            if not _is_file(path):
                raise ValidationError("待还原文件不存在或不是普通文件，请检查路径后重新添加。")
            if path.suffix.lower() not in _RESTORE_SUFFIXES:
                raise ValidationError("仅支持 .xlsx / .md / .txt / .csv 文件。")
            inputs.append(path)

        vault_path = _path_or_validation_error(request.vault_path, "请选择映射表 vault.db。")
        if not _is_file(vault_path):
            raise ValidationError("映射表 vault.db 不存在或不是普通文件，请重新选择。")

        if request.output_dir is not None:
            output_dir = _path_or_validation_error(
                request.output_dir,
                "输出目录不能为空字符串；如需输出到各源文件同目录请留空。",
            )
            if _exists(output_dir) and not output_dir.is_dir():
                raise ValidationError("输出目录路径已存在同名文件，请更换输出目录。")

        try:
            planned = self.planned_restore_outputs(request)
            input_keys = {_path_key(path) for path in inputs}
            planned_keys = [_path_key(path) for path in planned]
        except (TypeError, ValueError, OSError):
            raise ValidationError("无法计算还原输出路径，请检查输入文件与输出目录。") from None

        seen_keys: set[str] = set()
        for key in planned_keys:
            if key in seen_keys:
                raise ValidationError("多个待还原文件将生成同名输出文件，请修改输出目录或分批还原。")
            seen_keys.add(key)

        for key in planned_keys:
            if key in input_keys:
                raise ValidationError(
                    "还原输出路径与某个待还原输入文件相同，继续会覆盖源文件，请修改输出目录或分批还原。"
                )

    def run_restore(self, request: RestoreRequest) -> RestoreOutcome:
        """校验后调用 core 批量还原并映射为 RestoreOutcome；异常翻译为受控 ServiceError。"""
        self.validate_restore_request(request)
        try:
            stats_list = Restorer(request.vault_path).restore_batch(
                input_paths=list(request.input_paths),
                output_dir=request.output_dir,
                restore_numbers=request.restore_numbers,
                dry_run=request.dry_run,
            )
        except (ValidationError, ServiceError):
            raise
        except PermissionError:
            raise ServiceError(_MSG_PERMISSION) from None
        except FileNotFoundError:
            raise ServiceError(_MSG_FILE_NOT_FOUND) from None
        except UnicodeDecodeError:
            # UnicodeDecodeError 是 ValueError 的子类，必须先捕获。
            raise ServiceError(_MSG_NOT_UTF8) from None
        except ValueError:
            raise ServiceError(_MSG_BAD_VALUE) from None
        except Exception as exc:
            raise ServiceError(_MSG_UNEXPECTED.format(error_type=type(exc).__name__)) from None

        try:
            return self._to_restore_outcome(request, stats_list)
        except (AttributeError, KeyError, TypeError, ValueError, OverflowError):
            raise ServiceError(_MSG_CORE_CONTRACT) from None

    @staticmethod
    def _to_restore_outcome(request: RestoreRequest, stats_list: object) -> RestoreOutcome:
        """把 core 的 RestoreStats 列表映射为 RestoreOutcome；totals 为五项明细的逐项和。"""
        stats = list(stats_list)  # type: ignore[arg-type]
        if len(stats) != len(request.input_paths):
            raise ValueError("restore_batch returned an unexpected number of stats")
        rows: list[RestoreFileRow] = []
        for item in stats:
            rows.append(
                RestoreFileRow(
                    input_path=Path(item.input_path),
                    output_path=Path(item.output_path),
                    new_sheets=int(item.new_sheets),
                    header_restorations=int(item.header_restorations),
                    token_replacements=int(item.token_replacements),
                    numeric_restorations=int(item.numeric_restorations),
                    unknown_tokens=int(item.unknown_tokens),
                )
            )
        totals = RestoreTotals(
            new_sheets=sum(row.new_sheets for row in rows),
            header_restorations=sum(row.header_restorations for row in rows),
            token_replacements=sum(row.token_replacements for row in rows),
            numeric_restorations=sum(row.numeric_restorations for row in rows),
            unknown_tokens=sum(row.unknown_tokens for row in rows),
        )
        return RestoreOutcome(dry_run=request.dry_run, files=tuple(rows), totals=totals)
