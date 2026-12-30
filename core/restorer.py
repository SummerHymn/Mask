"""一键批量还原模块：使用同一份 vault.db 还原多个不同格式的文件（.md / .txt / .csv / .xlsx）。"""

from __future__ import annotations

import logging
import re
from dataclasses import dataclass, field
from pathlib import Path
from typing import Dict, Iterable, List, Optional

import openpyxl

from core.numeric import inverse_scale_value, is_formula
from core.vault import TOKEN_SEPARATOR, Vault

logger = logging.getLogger(__name__)

_COL_TOKEN_RE = re.compile(r"^COL" + re.escape(TOKEN_SEPARATOR) + r"\d+$")
_RESIDUAL_TOKEN_RE = re.compile(r"(?<![A-Za-z])(?:DRUG|SUP|CUS|GRP|PER|BAT|NOTE|ID)" + re.escape(TOKEN_SEPARATOR) + r"\d{2,}(?!\d)")
_SUMMARY_SKIP_PREFIXES = ("合计", "总计", "小计", "汇总", "total", "subtotal", "grand total")


@dataclass
class RestoreStats:
    input_path: str
    output_path: str
    token_replacements: int = 0
    numeric_restorations: int = 0
    header_restorations: int = 0
    new_sheets: int = 0
    unknown_tokens: int = 0
    dry_run: bool = False
    details: Dict[str, int] = field(default_factory=dict)
    warnings: List[str] = field(default_factory=list)


class Restorer:
    """基于本地 vault.db 的可复用批量还原器。"""

    def __init__(self, vault_path: Path | str) -> None:
        self.vault_path = Path(vault_path)
        self._load_rules()

    def _load_rules(self) -> None:
        """从 vault.db 加载双向映射（含按 Sheet 隔离的表头映射）与数值缩放系数。"""
        with Vault(self.vault_path) as vault:
            rows = vault.conn.execute("SELECT domain, token, raw_value FROM token_map").fetchall()
            scale_rows = vault.conn.execute("SELECT column_key, scale_factor FROM numeric_scale").fetchall()
            has_header_cols = vault.conn.execute(
                "SELECT 1 FROM sqlite_master WHERE type='table' AND name='header_columns'"
            ).fetchone() is not None
            header_col_rows = (
                vault.conn.execute(
                    "SELECT sheet_name, col_index, col_token, raw_header FROM header_columns"
                ).fetchall()
                if has_header_cols
                else []
            )

        self.token_to_raw: Dict[str, str] = {}
        self.header_map: Dict[tuple[str, str], str] = {}
        self.legacy_header_map: Dict[str, str] = {}
        self.known_sheets: set[str] = set()
        self.col_meta_by_sheet: Dict[str, Dict[int, tuple[str, str]]] = {}
        self.known_headers_by_sheet: Dict[str, set[str]] = {}

        for domain, tok, raw in rows:
            if domain == "__HEADER__":
                if "!" in tok:
                    sheet_name, col_tok = tok.split("!", 1)
                    prefix = f"{sheet_name}:"
                    clean_header = raw[len(prefix):] if raw.startswith(prefix) else raw
                    self.header_map[(sheet_name, col_tok)] = clean_header
                    self.known_sheets.add(sheet_name)
                    self.known_headers_by_sheet.setdefault(sheet_name, set()).add(clean_header.strip())
                    # 允许文本报告中的 "Sheet1!COL_12" 还原为纯原始表头
                    self.token_to_raw[tok] = clean_header
                else:
                    # 兼容 V0.1 无 Sheet 前缀的表头记录
                    self.legacy_header_map[tok] = raw
                    self.token_to_raw[tok] = raw
            else:
                self.token_to_raw[tok] = raw

        for sheet_name, col_index, col_token, raw_header in header_col_rows:
            self.col_meta_by_sheet.setdefault(sheet_name, {})[int(col_index)] = (col_token, raw_header)
            self.known_sheets.add(sheet_name)
            self.known_headers_by_sheet.setdefault(sheet_name, set()).add(str(raw_header).strip())

        # 按 token 长度倒序编译，避免短 token 误替换长 token 前缀
        self.sorted_tokens: List[str] = sorted(self.token_to_raw.keys(), key=len, reverse=True)
        # R-P1-2：仅当所有已知 token 都含共享分隔符时，才可对不含分隔符的字符串跳过双正则扫描
        self._all_tokens_use_separator: bool = all(TOKEN_SEPARATOR in tok for tok in self.token_to_raw)
        if self.sorted_tokens:
            joined = "|".join(re.escape(tok) for tok in self.sorted_tokens)
            # 防止匹配到更长标识符的中间片段（同时兼容复合键 DRUG_001SUP_001）
            self._token_pattern: Optional[re.Pattern[str]] = re.compile(
                rf"(?<![A-Za-z])(?:{joined})(?!\d)"
            )
        else:
            self._token_pattern = None

        # scale_key 形如 "Sheet1:COL_11" -> 建立 (sheet, col_token) 与 col_token 两级索引
        self.scale_map: Dict[str, float] = {k: float(v) for k, v in scale_rows}
        self.col_scale_fallback: Dict[str, float] = {}
        for key, factor in self.scale_map.items():
            if ":" in key:
                sheet_name, col_part = key.split(":", 1)
                self.known_sheets.add(sheet_name)
                self.col_scale_fallback[col_part] = factor
            else:
                self.col_scale_fallback[key] = factor

    def restore_text(self, text: str) -> tuple[str, int]:
        """还原单段文本中的全部 Token，返回 (还原后文本, 替换次数)。"""
        if not text or not self._token_pattern:
            return text, 0
        count = 0

        def _repl(match: re.Match[str]) -> str:
            nonlocal count
            count += 1
            tok = match.group(0)
            return self.token_to_raw.get(tok, tok)

        return self._token_pattern.sub(_repl, text), count

    def _count_unknown_tokens(self, text: str) -> int:
        if not text:
            return 0
        return sum(1 for _ in _RESIDUAL_TOKEN_RE.finditer(text))

    def restore_file(
        self,
        input_path: Path | str,
        output_path: Optional[Path | str] = None,
        restore_numbers: bool = True,
        dry_run: bool = False,
        allow_values_view: bool = False,
    ) -> RestoreStats:
        """还原单个文件（自动识别 .xlsx 或文本类 .md / .txt / .csv）；dry_run=True 时仅预览统计不写盘。"""
        src = Path(input_path)
        if not allow_values_view and src.suffix.lower() == ".xlsx" and "_values_for_llm" in src.stem.lower():
            raise ValueError(
                f"检测到输入文件 '{src.name}' 是供 LLM 阅读的值视图（不含公式，不可逆），"
                "已拦截还原以防公式丢失。请改选对应的 'masked.xlsx'（公式保留版）进行还原。"
            )
        if output_path is None:
            dst = src.with_name(f"{src.stem}_restored{src.suffix}")
        else:
            dst = Path(output_path)
        if not dry_run:
            dst.parent.mkdir(parents=True, exist_ok=True)

        suffix = src.suffix.lower()
        if suffix == ".xlsx":
            return self._restore_xlsx(src, dst, restore_numbers=restore_numbers, dry_run=dry_run)
        return self._restore_text_file(src, dst, dry_run=dry_run)

    def restore_batch(
        self,
        input_paths: Iterable[Path | str],
        output_dir: Optional[Path | str] = None,
        restore_numbers: bool = True,
        dry_run: bool = False,
    ) -> List[RestoreStats]:
        """使用同一套 vault.db 规则批量还原多个文件（支持 dry_run=True 预览）。"""
        results: List[RestoreStats] = []
        out_root = Path(output_dir) if output_dir else None
        for p in input_paths:
            src = Path(p)
            dst = (out_root / f"{src.stem}_restored{src.suffix}") if out_root else None
            results.append(self.restore_file(src, dst, restore_numbers=restore_numbers, dry_run=dry_run))
        return results

    def _restore_text_file(self, src: Path, dst: Path, dry_run: bool = False) -> RestoreStats:
        content = src.read_text(encoding="utf-8")
        restored, count = self.restore_text(content)
        unknown = self._count_unknown_tokens(restored)
        if not dry_run:
            dst.write_text(restored, encoding="utf-8")
        return RestoreStats(
            input_path=str(src),
            output_path=str(dst),
            token_replacements=count,
            unknown_tokens=unknown,
            dry_run=dry_run,
        )

    def _match_preserved_header_cell(
        self,
        sheet_name: str,
        col_index: int,
        text: str,
    ) -> tuple[str, str]:
        """按列位置校验未替换为 COL_XX 的保留表头单元格，返回 (MATCH|AMBIGUOUS|NONE, token或告警信息)。"""
        norm = text.strip()
        if not norm or is_formula(norm) or _COL_TOKEN_RE.match(norm):
            return "NONE", ""
        known_headers = self.known_headers_by_sheet.get(sheet_name)
        if not known_headers:
            return "NONE", ""

        sheet_meta = self.col_meta_by_sheet.get(sheet_name)
        if sheet_meta:
            rec = sheet_meta.get(col_index)
            if rec is not None:
                col_tok, raw_header = rec
                if raw_header.strip() == norm:
                    return "MATCH", col_tok
                if norm in known_headers and f"{sheet_name}:{col_tok}" in self.scale_map:
                    return (
                        "AMBIGUOUS",
                        f"RESTORE_HEADER_AMBIGUOUS: {sheet_name}!C{col_index} 表头 '{norm}' 与 vault 记录 '{raw_header.strip()}' 不一致，跳过该列逆缩放",
                    )
                return "NONE", ""
            if norm in known_headers:
                return (
                    "AMBIGUOUS",
                    f"RESTORE_HEADER_AMBIGUOUS: {sheet_name}!C{col_index} 表头 '{norm}' 位置不在 vault 记录中，无法唯一定位缩放系数",
                )
            return "NONE", ""

        # 旧版 vault.db（无 header_columns 表）回退：按精确列号 COL_XX 校验
        candidate_tok = f"COL_{col_index:02d}"
        recorded_raw = self.header_map.get((sheet_name, candidate_tok))
        if recorded_raw is not None:
            if recorded_raw.strip() == norm:
                return "MATCH", candidate_tok
            if norm in known_headers and f"{sheet_name}:{candidate_tok}" in self.scale_map:
                return (
                    "AMBIGUOUS",
                    f"RESTORE_HEADER_AMBIGUOUS: {sheet_name}!C{col_index} 表头 '{norm}' 与旧版 vault 记录 '{recorded_raw.strip()}' 冲突，跳过该列逆缩放",
                )
            return "NONE", ""
        # 旧版 vault.db 因 INSERT OR IGNORE 丢失重名表头记录时，仅在同位置存在缩放键且词名确属本表表头时匹配
        if norm in known_headers and f"{sheet_name}:{candidate_tok}" in self.scale_map:
            return "MATCH", candidate_tok
        return "NONE", ""

    @staticmethod
    def _row_looks_like_data_or_summary(ws, row: int, max_col: int) -> bool:
        for c in range(1, max_col + 1):
            v = ws.cell(row, c).value
            if v is None:
                continue
            if isinstance(v, (int, float)) and not isinstance(v, bool):
                return True
            if isinstance(v, str):
                s = v.strip()
                if is_formula(s):
                    return True
                low = s.lower()
                if any(low == p or low.startswith(p + "：") or low.startswith(p + ":") for p in _SUMMARY_SKIP_PREFIXES):
                    return True
        return False

    def _detect_header_rows(
        self,
        ws,
        max_scan_rows: int = 20,
        warnings: Optional[List[str]] = None,
    ) -> tuple[List[int], Dict[int, str]]:
        """动态识别工作表中的脱敏表头行（支持 COL_XX、保留标准财务表头、重名表头与多级合并表头）。"""
        header_rows: List[int] = []
        col_tokens: Dict[int, str] = {}
        preserved_by_row: Dict[int, Dict[int, str]] = {}
        ambiguous_by_row: Dict[int, List[str]] = {}
        scan_limit = min(ws.max_row, max_scan_rows)
        max_col = ws.max_column
        is_known_sheet = ws.title in self.known_sheets
        sheet_scale_keys = {
            k for k in self.scale_map if k.startswith(f"{ws.title}:")
        }

        for r in range(1, scan_limit + 1):
            row_hits: Dict[int, str] = {}
            row_preserved: Dict[int, str] = {}
            row_ambiguous: List[str] = []
            for c in range(1, max_col + 1):
                val = ws.cell(r, c).value
                if not isinstance(val, str):
                    continue
                tok = val.strip()
                if _COL_TOKEN_RE.match(tok):
                    if (
                        (ws.title, tok) in self.header_map
                        or tok in self.legacy_header_map
                        or f"{ws.title}:{tok}" in self.scale_map
                        or (not is_known_sheet and tok in self.col_scale_fallback)
                    ):
                        row_hits[c] = tok
                    continue
                if is_known_sheet:
                    status, info = self._match_preserved_header_cell(ws.title, c, val)
                    if status == "MATCH":
                        row_preserved[c] = info
                    elif status == "AMBIGUOUS":
                        row_ambiguous.append(info)
            if row_preserved:
                preserved_by_row[r] = row_preserved
            if row_ambiguous:
                ambiguous_by_row[r] = row_ambiguous

            if row_hits:
                header_rows.append(r)
                for c, tok in row_hits.items():
                    col_tokens[c] = tok
                for c, tok in row_preserved.items():
                    col_tokens.setdefault(c, tok)
            elif header_rows:
                # 表头行通常连续；遇到首个非表头行即停止向数据区扫描
                break

        # 若整表无 COL_XX 表头，回退识别保留标准财务表头行（严格过滤含数值/公式/汇总词的数据行）
        if not header_rows and is_known_sheet and preserved_by_row:
            best_row = 0
            best_score = (0, 0)
            for r, p_hits in preserved_by_row.items():
                if self._row_looks_like_data_or_summary(ws, r, max_col):
                    continue
                scale_hits = sum(1 for tok in p_hits.values() if f"{ws.title}:{tok}" in sheet_scale_keys)
                score = (len(p_hits), scale_hits)
                if len(p_hits) >= 2 or scale_hits >= 1:
                    if score > best_score:
                        best_score = score
                        best_row = r
            if best_row > 0:
                header_rows.append(best_row)
                col_tokens.update(preserved_by_row[best_row])

        if warnings is not None:
            for r in header_rows:
                for msg in ambiguous_by_row.get(r, ()):
                    warnings.append(msg)
                    logger.warning(msg)
            if not header_rows and sheet_scale_keys:
                msg = (
                    f"RESTORE_HEADER_AMBIGUOUS: 工作表 '{ws.title}' 在 vault 中存在 {len(sheet_scale_keys)} 个缩放列，"
                    "但未定位到可信表头行，已跳过数值逆缩放以防错还原"
                )
                warnings.append(msg)
                logger.warning(msg)

        return header_rows, col_tokens

    def _restore_xlsx(
        self,
        src: Path,
        dst: Path,
        restore_numbers: bool = True,
        dry_run: bool = False,
    ) -> RestoreStats:
        # R-P1-1：还原输入（值视图或公式版）不再解析外部链接；输出因此不携带 externalLinks 部件
        wb = openpyxl.load_workbook(str(src), data_only=False, keep_links=False)
        token_hits = 0
        num_hits = 0
        header_hits = 0
        new_sheets = 0
        unknown_tokens = 0
        warnings: List[str] = []

        for ws in wb.worksheets:
            max_row = ws.max_row
            max_col = ws.max_column
            is_known_sheet = ws.title in self.known_sheets
            if self.known_sheets and not is_known_sheet:
                new_sheets += 1
            header_rows, col_tokens = self._detect_header_rows(ws, warnings=warnings)
            header_row_set = set(header_rows)
            first_data_row = (max(header_rows) + 1) if header_rows else 2

            # 按 Sheet 严格优先匹配缩放系数；已知原 Sheet 禁用跨表 fallback 防串表误除
            col_factors: Dict[int, float] = {}
            for c, col_tok in col_tokens.items():
                key = f"{ws.title}:{col_tok}"
                if key in self.scale_map:
                    col_factors[c] = self.scale_map[key]
                elif not is_known_sheet and col_tok in self.col_scale_fallback:
                    col_factors[c] = self.col_scale_fallback[col_tok]

            # 1) 还原表头行中的 COL_XX（跳过 MergedCell 与公式单元格）
            for hr in header_rows:
                for c in range(1, max_col + 1):
                    cell = ws.cell(hr, c)
                    val = cell.value
                    if not isinstance(val, str) or is_formula(val):
                        continue
                    tok = val.strip()
                    if not _COL_TOKEN_RE.match(tok):
                        continue
                    raw_header = self.header_map.get((ws.title, tok))
                    if raw_header is None:
                        raw_header = self.legacy_header_map.get(tok)
                    if raw_header is not None:
                        cell.value = raw_header
                        header_hits += 1

            # 2) 还原数据行（实体 Token + 数值逆缩放 + 残余未知 Token 计数）
            for r in range(1, max_row + 1):
                if r in header_row_set:
                    continue
                for c in range(1, max_col + 1):
                    cell = ws.cell(r, c)
                    val = cell.value
                    if isinstance(val, str) and val and not is_formula(val):
                        if not self._all_tokens_use_separator or TOKEN_SEPARATOR in val:
                            # R-P1-2：不含共享分隔符的文本不可能命中已知 token 或 residual 正则，跳过双正则
                            new_val, cnt = self.restore_text(val)
                            if cnt:
                                cell.value = new_val
                                token_hits += cnt
                            unknown_tokens += self._count_unknown_tokens(new_val)
                    elif (
                        restore_numbers
                        and r >= first_data_row
                        and c in col_factors
                        and isinstance(val, (int, float))
                        and not isinstance(val, bool)
                    ):
                        factor = col_factors[c]
                        if factor > 0:
                            cell.value = inverse_scale_value(val, factor)
                            num_hits += 1

        if not dry_run:
            wb.save(str(dst))
        return RestoreStats(
            input_path=str(src),
            output_path=str(dst),
            token_replacements=token_hits,
            numeric_restorations=num_hits,
            header_restorations=header_hits,
            new_sheets=new_sheets,
            unknown_tokens=unknown_tokens,
            dry_run=dry_run,
            warnings=warnings,
        )
