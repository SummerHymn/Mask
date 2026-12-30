"""Mask01 离线表格脱敏与还原命令行入口（CLI + 基础交互式向导）。

用法示例：
  1. 交互模式：
     python main.py
  2. 命令行脱敏：
     python main.py mask --input data.xlsx --out-dir out_dir
  3. 命令行逆脱敏：
     python main.py restore --input out_dir/data_masked.xlsx --vault out_dir/vault.db
"""

from __future__ import annotations

import argparse
import sys
import time
from pathlib import Path
from typing import List, Optional, Sequence

from core.health_check import HealthCheckItem
from core.pipeline import desensitize_xlsx
from core.restorer import Restorer


def _clean_path(raw: str) -> str:
    """清理终端粘贴或拖拽路径时附带的首尾空白与成对引号。"""
    text = raw.strip()
    if len(text) >= 2 and text[0] == text[-1] and text[0] in ('"', "'"):
        text = text[1:-1].strip()
    return text


def _configure_stdio() -> None:
    for stream in (sys.stdout, sys.stderr):
        reconfigure = getattr(stream, "reconfigure", None)
        if callable(reconfigure):
            try:
                reconfigure(encoding="utf-8", errors="replace")
            except (OSError, ValueError):
                pass


def _resolve_mask_paths(
    input_path: Path,
    out_dir: Optional[Path] = None,
    output_path: Optional[Path] = None,
    vault_path: Optional[Path] = None,
) -> tuple[Path, Path, Path, Path, Path]:
    base_dir = out_dir if out_dir is not None else (
        output_path.parent if output_path is not None else input_path.parent / f"output_{input_path.stem}"
    )
    resolved_output = output_path if output_path is not None else base_dir / f"{input_path.stem}_masked.xlsx"
    resolved_vault = vault_path if vault_path is not None else base_dir / "vault.db"
    resolved_audit = base_dir / "audit_report.md"
    resolved_howtoread = base_dir / "howtoread_local.md"
    return base_dir, resolved_output, resolved_vault, resolved_audit, resolved_howtoread


def run_mask(
    input_path: str | Path,
    out_dir: Optional[str | Path] = None,
    output_path: Optional[str | Path] = None,
    vault_path: Optional[str | Path] = None,
    scale_factor: Optional[float] = None,
    export_values_view: bool = True,
    include_column_meaning: bool = False,
    include_sheets: Optional[Sequence[str]] = None,
    round_ratios: Optional[int] = None,
) -> int:
    src = Path(_clean_path(str(input_path)))
    if not src.exists() or not src.is_file():
        print(f"[错误] 输入文件不存在：{src}", file=sys.stderr)
        return 1
    if src.suffix.lower() != ".xlsx":
        print(f"[错误] 脱敏仅支持 .xlsx 文件，当前输入为：{src.name}", file=sys.stderr)
        return 1

    _, out_file, v_file, audit_file, howtoread_file = _resolve_mask_paths(
        src,
        out_dir=Path(_clean_path(str(out_dir))) if out_dir else None,
        output_path=Path(_clean_path(str(output_path))) if output_path else None,
        vault_path=Path(_clean_path(str(vault_path))) if vault_path else None,
    )

    print(f"正在脱敏：{src}")
    start = time.perf_counter()
    try:
        res = desensitize_xlsx(
            input_path=src,
            output_path=out_file,
            vault_path=v_file,
            audit_path=audit_file,
            howtoread_path=howtoread_file,
            scale_factor=scale_factor,
            include_column_meaning=include_column_meaning,
            export_values_view=export_values_view,
            include_sheets=list(include_sheets) if include_sheets else None,
            round_ratios=round_ratios,
        )
    except ValueError as exc:
        print(f"[错误] 参数校验失败：{exc}", file=sys.stderr)
        return 1
    except Exception as exc:
        print(f"[错误] 脱敏失败：{exc}", file=sys.stderr)
        return 1
    elapsed = time.perf_counter() - start

    print(f"\n[完成] 脱敏已完成（耗时 {elapsed:.2f}s）")
    print(f"  - 脱敏表格（公式保留版）：{res['output_path']}")
    if res.get("values_view_path"):
        print(f"  - LLM 值视图（推荐外发）：{res['values_view_path']}")
    print(f"  - 映射表（请妥善本地保存）：{v_file}")
    print(f"  - 审计报告：{res['audit_path']}")
    print(f"  - 本地阅读指引：{res['howtoread_path']}")
    print(f"  - LLM 阅读指引：{res['howtoread_llm_path']}")
    print(
        f"  - 统计：有效列 {res['columns']} | 自由文本命中 {res['free_text_hits']} "
        f"| 正则兜底命中 {res['regex_fallback_hits']} | 模糊警示 {res['fuzzy_alerts']} 对"
    )
    health_checks = res.get("health_checks") or []
    if health_checks:
        print("\n导出前 3 行自动体检：")
        for hc in health_checks:
            print(HealthCheckItem(**hc).format_line())

    warnings = res.get("warnings") or []
    if warnings:
        print(f"  - 告警：共 {len(warnings)} 条（详见 audit_report.md）")

    sample_target = res.get("values_view_path") or res["output_path"]
    print("\n下一步逆脱敏命令示例：")
    print(f'  python main.py restore --input "{sample_target}" --vault "{v_file}"')
    return 0


def run_restore(
    input_paths: Sequence[str | Path],
    vault_path: str | Path,
    output_path: Optional[str | Path] = None,
    out_dir: Optional[str | Path] = None,
    restore_numbers: bool = True,
    dry_run: bool = False,
) -> int:
    v_file = Path(_clean_path(str(vault_path)))
    if not v_file.exists() or not v_file.is_file():
        print(f"[错误] 映射表 vault.db 不存在：{v_file}", file=sys.stderr)
        return 1

    sources: List[Path] = [Path(_clean_path(str(p))) for p in input_paths]
    if not sources:
        print("[错误] 未提供待还原的输入文件。", file=sys.stderr)
        return 1

    missing = [str(p) for p in sources if not p.exists() or not p.is_file()]
    if missing:
        print(f"[错误] 以下待还原文件不存在：{', '.join(missing)}", file=sys.stderr)
        return 1

    if output_path and len(sources) > 1:
        print("[错误] 批量还原多个文件时请使用 --out-dir，不能同时指定单个 --output。", file=sys.stderr)
        return 1

    try:
        restorer = Restorer(v_file)
        if len(sources) == 1 and output_path:
            dst = Path(_clean_path(str(output_path)))
            results = [
                restorer.restore_file(sources[0], dst, restore_numbers=restore_numbers, dry_run=dry_run)
            ]
        elif out_dir:
            target_dir = Path(_clean_path(str(out_dir)))
            results = restorer.restore_batch(
                sources, output_dir=target_dir, restore_numbers=restore_numbers, dry_run=dry_run
            )
        else:
            results = restorer.restore_batch(
                sources, output_dir=None, restore_numbers=restore_numbers, dry_run=dry_run
            )
    except Exception as exc:
        print(f"[错误] 逆脱敏失败：{exc}", file=sys.stderr)
        return 1

    tag = "干跑预览（未写入文件）" if dry_run else "逆脱敏已完成"
    print(f"\n[完成] {tag}（共 {len(results)} 个文件）")
    for stat in results:
        print(f"  - 输入：{stat.input_path}")
        if not dry_run:
            print(f"    输出：{stat.output_path}")
        print(
            f"    新增工作表：{stat.new_sheets} 个 | 表头还原：{stat.header_restorations} 个 | "
            f"Token 还原：{stat.token_replacements} 次 | 数值逆还原：{stat.numeric_restorations} 个 | "
            f"未识别残余 Token：{stat.unknown_tokens} 处"
        )
    return 0


def _prompt_existing_file(prompt: str, required_suffix: Optional[str] = None) -> Optional[Path]:
    while True:
        try:
            raw = input(prompt)
        except (EOFError, KeyboardInterrupt):
            return None
        cleaned = _clean_path(raw)
        if not cleaned:
            print("  路径不能为空，请重新输入。")
            continue
        path = Path(cleaned)
        if not path.exists() or not path.is_file():
            print(f"  [提示] 文件不存在：{path}")
            continue
        if required_suffix and path.suffix.lower() != required_suffix.lower():
            print(f"  [提示] 需要 {required_suffix} 文件，当前为：{path.name}")
            continue
        return path


def _prompt_optional(prompt: str) -> Optional[str]:
    try:
        raw = input(prompt)
    except (EOFError, KeyboardInterrupt):
        return None
    cleaned = _clean_path(raw)
    return cleaned or None


def run_interactive() -> int:
    print("========================================")
    print("  Mask01 离线表格脱敏与逆脱敏工具（CLI）")
    print("========================================")
    while True:
        print("\n请选择操作：")
        print("  [1] 文件脱敏（生成脱敏文件与映射表 vault.db）")
        print("  [2] 逆脱敏还原（加载 vault.db 还原文件）")
        print("  [0] 退出")
        try:
            choice = input("请输入选项 [0/1/2]：").strip()
        except (EOFError, KeyboardInterrupt):
            print("\n已退出。")
            return 0

        if choice == "0":
            print("已退出。")
            return 0

        if choice == "1":
            src = _prompt_existing_file("请输入待脱敏的 .xlsx 文件路径：", required_suffix=".xlsx")
            if src is None:
                print("\n已退出。")
                return 0
            out_dir = _prompt_optional("请输入输出目录（直接回车使用默认目录）：")
            vault_path = _prompt_optional("请输入映射表 vault.db 保存路径（直接回车放在输出目录）：")
            scale_raw = _prompt_optional("请输入数值缩放系数（直接回车启用多缩放组随机系数）：")
            scale_factor: Optional[float] = None
            if scale_raw is not None:
                try:
                    scale_factor = float(scale_raw)
                except ValueError:
                    print(f"  [提示] 无法解析缩放系数 '{scale_raw}'，将启用多缩放组随机系数。")
                    scale_factor = None
            run_mask(
                input_path=src,
                out_dir=out_dir,
                vault_path=vault_path,
                scale_factor=scale_factor,
            )
            continue

        if choice == "2":
            src = _prompt_existing_file("请输入待还原的文件路径（.xlsx / .md / .txt / .csv）：")
            if src is None:
                print("\n已退出。")
                return 0
            v_file = _prompt_existing_file("请输入映射表 vault.db 文件路径：")
            if v_file is None:
                print("\n已退出。")
                return 0
            out_file = _prompt_optional("请输入还原后输出文件路径（直接回车默认同目录 *_restored）：")
            run_restore(
                input_paths=[src],
                vault_path=v_file,
                output_path=out_file,
            )
            continue

        print("  [提示] 无效选项，请输入 0、1 或 2。")


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="main.py",
        description="Mask01 离线表格脱敏与逆脱敏命令行工具（不带参数运行可进入交互向导）",
    )
    subparsers = parser.add_subparsers(dest="command")

    p_mask = subparsers.add_parser("mask", help="对 .xlsx 执行脱敏并保存映射表 vault.db")
    p_mask.add_argument("-i", "--input", required=True, help="待脱敏的 .xlsx 文件路径")
    p_mask.add_argument("-d", "--out-dir", default=None, help="输出目录（默认：输入文件同级 output_<stem>）")
    p_mask.add_argument("-o", "--output", default=None, help="脱敏后 .xlsx 文件路径（可选）")
    p_mask.add_argument("-v", "--vault", default=None, help="映射表 vault.db 保存路径（可选）")
    p_mask.add_argument(
        "-s",
        "--scale-factor",
        type=float,
        default=None,
        help="固定数值乘性缩放系数（可选；不传时默认启用 V0.5 多缩放组独立随机系数）",
    )
    p_mask.add_argument("--no-values-view", action="store_true", help="不生成 *_values_for_llm.xlsx 值视图")
    p_mask.add_argument("--include-meaning", action="store_true", help="在 howtoread_llm.md 中附带通用列义")
    p_mask.add_argument(
        "--include-sheets",
        nargs="+",
        default=None,
        help="最小导出模式：仅处理并导出指定名称的工作表",
    )
    p_mask.add_argument(
        "--round-ratios",
        type=int,
        default=None,
        help="高敏防指纹模式：将比率列（RATE_RATIO）轻度舍入至指定小数位（如 2 或 3）",
    )

    p_restore = subparsers.add_parser("restore", help="使用 vault.db 对脱敏文件或分析报告执行逆脱敏")
    p_restore.add_argument(
        "-i",
        "--input",
        required=True,
        nargs="+",
        help="待还原的文件路径（支持 .xlsx / .md / .txt / .csv，可传多个）",
    )
    p_restore.add_argument("-v", "--vault", required=True, help="脱敏时生成的映射表 vault.db 路径")
    p_restore.add_argument("-o", "--output", default=None, help="单文件还原输出路径（可选）")
    p_restore.add_argument("-d", "--out-dir", default=None, help="批量还原输出目录（可选）")
    p_restore.add_argument("--no-restore-numbers", action="store_true", help="仅还原 Token，不做数值逆缩放")
    p_restore.add_argument("--dry-run", action="store_true", help="干跑预览：仅输出还原统计与异常提示，不写入文件")

    return parser


def main(argv: Optional[Sequence[str]] = None) -> int:
    _configure_stdio()
    args_list = list(sys.argv[1:] if argv is None else argv)
    if not args_list:
        return run_interactive()

    parser = build_parser()
    args = parser.parse_args(args_list)

    if args.command == "mask":
        return run_mask(
            input_path=args.input,
            out_dir=args.out_dir,
            output_path=args.output,
            vault_path=args.vault,
            scale_factor=args.scale_factor,
            export_values_view=not args.no_values_view,
            include_column_meaning=args.include_meaning,
            include_sheets=args.include_sheets,
            round_ratios=args.round_ratios,
        )
    if args.command == "restore":
        return run_restore(
            input_paths=args.input,
            vault_path=args.vault,
            output_path=args.output,
            out_dir=args.out_dir,
            restore_numbers=not args.no_restore_numbers,
            dry_run=args.dry_run,
        )

    parser.print_help()
    return 1


if __name__ == "__main__":
    raise SystemExit(main())
