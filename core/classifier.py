"""V0.2.1 列路由分类器：正则命中率 -> 布尔FLAG保护 -> 场景加权关键词 -> 数值分布画像 -> 模糊/语义匹配。"""

from __future__ import annotations

import json
import re
from dataclasses import dataclass
from pathlib import Path
from typing import Dict, Iterable, List, Optional, Sequence

from rapidfuzz import fuzz

from core.numeric import is_excel_error, is_formula
from core.semantic import NullSemanticScorer, SemanticScorer
from core.text_scrubber import DEFAULT_RULES_PATH, TextScrubber
from packs import PackSpec, get_active_rules, load_packs, merge_packs


DEFAULT_PROFILE_PATH = Path(__file__).resolve().parent.parent / "config" / "profiles" / "procurement.json"
YEAR_RANGE_RE = re.compile(r"\d{2,4}\s*[-~—至]\s*\d{2,4}")
FLAG_HEADER_HINTS = ("是否", "能否", "有无", "flag", "标志", "标记")
FLAG_VALUES = {"是", "否", "y", "n", "yes", "no", "true", "false", "0", "1"}

# 通用敏感标识词（命中 -> TOKENIZE，禁止按金额 SCALE）
SENSITIVE_ID_CN_HINTS = (
    "卡号", "银行卡", "账号", "证件号", "身份证", "手机号", "电话", "工号", "员工编号",
)
SENSITIVE_ID_EN_RE = re.compile(
    r"(?i)(?:^|[^a-z])(?:order\s+id|customer\s+ids?|id)(?:$|[^a-z])"
)

# 通用结构/序号词（命中 -> KEEP，不参与缩放）
STRUCTURAL_SEQ_CN_HINTS = ("行次", "序号", "版本")
STRUCTURAL_SEQ_EN_RE = re.compile(
    r"(?i)(?:^|[^a-z])(?:version|stt)(?:$|[^a-z])"
)

_PURE_LONG_DIGITS_RE = re.compile(r"^\d{12,}$")


@dataclass
class ColumnDecision:
    col_index: int
    header: str
    category: str
    action: str  # TOKENIZE / SCALE / FREE_TEXT / KEEP / SKIP_EMPTY
    prefix: Optional[str] = None
    domain: str = ""  # 规范化实体域（用于 vault 命名空间，绝不使用原始中文表头）
    confidence: float = 0.0
    reason: str = ""


@dataclass
class ColumnProfile:
    non_empty_count: int
    numeric_count: int
    numeric_ratio: float
    in_unit_range_ratio: float
    error_count: int


PREFIX_MAP = {
    "DIRECT_ID": "ID",
    "ORG_SPACE": "ORG",
    "FLAG": "FLAG",
    "FREE_TEXT": "NOTE",
}

DOMAIN_MAP = {
    "DIRECT_ID": "DIRECT_ID",
    "ORG_SPACE": "ORG_SUP",
    "FLAG": "FLAG",
    "FREE_TEXT": "NOTE",
}


def profile_samples(samples: Iterable[object]) -> ColumnProfile:
    """提取列的数据分布画像，自动忽略空值与 Excel 错误字符串（#DIV/0! / #N/A）。"""
    non_empty = 0
    numeric_count = 0
    in_unit_range = 0
    error_count = 0

    for val in samples:
        if val is None or (isinstance(val, str) and not val.strip()):
            continue
        if is_excel_error(val):
            error_count += 1
            continue
        if is_formula(val):
            continue
        non_empty += 1
        if isinstance(val, (int, float)) and not isinstance(val, bool):
            numeric_count += 1
            if 0.0 <= float(val) <= 1.0:
                in_unit_range += 1

    numeric_ratio = (numeric_count / non_empty) if non_empty else 0.0
    unit_ratio = (in_unit_range / numeric_count) if numeric_count else 0.0
    return ColumnProfile(
        non_empty_count=non_empty,
        numeric_count=numeric_count,
        numeric_ratio=round(numeric_ratio, 4),
        in_unit_range_ratio=round(unit_ratio, 4),
        error_count=error_count,
    )


def _is_flag_values(samples: Iterable[object]) -> bool:
    vals = [
        str(s).strip().lower()
        for s in samples
        if s is not None and not is_formula(s) and not is_excel_error(s) and str(s).strip() != ""
    ]
    if not vals:
        return False
    return all(v in FLAG_VALUES for v in vals)


def _detect_id_shape_guard(samples: List[object]) -> Optional[tuple[str, str]]:
    """数值形态兜底（仅针对词表未命中的私有编号/账号列）：
    - 返回 ("TOKENIZE", reason) 表示疑似超长定长纯数字串（>=12位，如卡号/账号/税号）；
    - 返回 ("KEEP", reason) 表示全部为整数且呈严格等差递增序列（疑似流水号/序号/行次）；
    - 返回 None 表示未触发兜底。
    """
    cleaned = [
        v for v in samples
        if v is not None
        and not is_formula(v)
        and not is_excel_error(v)
        and not (isinstance(v, str) and not v.strip())
    ]
    if len(cleaned) < 3:
        return None

    # 1) 超长纯数字串（>=12 位，排除浮点数小数）
    long_digit_lens: List[int] = []
    all_pure_digits = True
    for v in cleaned:
        if isinstance(v, bool):
            all_pure_digits = False
            break
        if isinstance(v, int):
            s = str(v)
        elif isinstance(v, str):
            s = v.strip()
        elif isinstance(v, float) and v.is_integer() and abs(v) >= 1e11:
            s = str(int(v))
        else:
            all_pure_digits = False
            break
        if not _PURE_LONG_DIGITS_RE.match(s):
            all_pure_digits = False
            break
        long_digit_lens.append(len(s))
    if all_pure_digits and long_digit_lens and (max(long_digit_lens) - min(long_digit_lens) <= 2):
        return (
            "TOKENIZE",
            f"ID_SHAPE_GUARD: 检测到 {len(long_digit_lens)} 个 ≥12 位定长纯数字串（疑似卡号/账号/税号），禁止 SCALE",
        )

    # 2) 全整数且严格等差递增序列（至少 4 行，防止 3 行普通示例数据误伤）
    if len(cleaned) >= 4:
        int_vals: List[int] = []
        all_ints = True
        for v in cleaned:
            if isinstance(v, bool):
                all_ints = False
                break
            if isinstance(v, int):
                int_vals.append(v)
            elif isinstance(v, float) and v.is_integer():
                int_vals.append(int(v))
            else:
                all_ints = False
                break
        if all_ints and len(int_vals) >= 4:
            diffs = [int_vals[i + 1] - int_vals[i] for i in range(len(int_vals) - 1)]
            if all(d > 0 for d in diffs) and len(set(diffs)) == 1:
                step = diffs[0]
                return (
                    "KEEP",
                    f"ID_SHAPE_GUARD: 检测到 {len(int_vals)} 个连续等差递增整数（步长={step}，疑似流水号/行次），禁止 SCALE",
                )
    return None


class ColumnClassifier:
    """结合正则抽样、布尔保护、场景关键词权重、数值分布画像与可选语义模型的列分类器。"""

    def __init__(
        self,
        rules_path: Optional[Path] = None,
        profile_path: Optional[Path] = None,
        scrubber: Optional[TextScrubber] = None,
        semantic_scorer: Optional[SemanticScorer] = None,
        fuzzy_threshold: float = 70.0,
        max_header_len: int = 20,
        packs: Optional[Sequence[PackSpec]] = None,
    ) -> None:
        r_path = Path(rules_path) if rules_path else DEFAULT_RULES_PATH
        with r_path.open("r", encoding="utf-8") as f:
            rules_cfg = json.load(f)
        self.category_keywords: Dict[str, List[str]] = rules_cfg.get("category_keywords", {})

        p_path = Path(profile_path) if profile_path else DEFAULT_PROFILE_PATH
        if p_path.exists():
            with p_path.open("r", encoding="utf-8") as f:
                profile_cfg = json.load(f)
            self.category_weights: Dict[str, Dict[str, float]] = profile_cfg.get("category_weights", {})
        else:
            self.category_weights = {}

        pack_rules = get_active_rules() if packs is None else merge_packs(load_packs(packs))
        self.prefix_map: Dict[str, str] = {**PREFIX_MAP, **pack_rules.category_prefix_map}
        self.domain_map: Dict[str, str] = {**DOMAIN_MAP, **pack_rules.category_domain_map}
        self.org_group_hints = pack_rules.org_group_hints
        self.org_supplier_hints = pack_rules.org_supplier_hints

        self.scrubber = scrubber or TextScrubber(rules_path=r_path)
        self.semantic_scorer: SemanticScorer = semantic_scorer or NullSemanticScorer()
        self.fuzzy_threshold = fuzzy_threshold
        self.max_header_len = max_header_len

    def classify(self, col_index: int, header: Optional[str], samples: Iterable[object]) -> ColumnDecision:
        header_str = "" if header is None else str(header).strip()
        sample_list = list(samples)
        non_empty = [s for s in sample_list if s is not None and str(s).strip() != ""]

        if not header_str and not non_empty:
            return ColumnDecision(col_index, "", "EMPTY", "SKIP_EMPTY", confidence=1.0, reason="空列")

        # 0. 超长说明表头（如合并长注释）：不销毁数据，改为整格 NOTE 令牌化（防误判为供应商列）
        if len(header_str) > self.max_header_len:
            return ColumnDecision(
                col_index, header_str, "FREE_TEXT", "TOKENIZE", prefix="NOTE", domain="NOTE",
                confidence=0.9, reason=f"超长说明表头({len(header_str)}>{self.max_header_len})，整格 NOTE 令牌化",
            )

        # 1. 强特征正则抽样优先
        rule_rates = self.scrubber.detect_column_rule_rates(non_empty)
        for rule_name in ("PHONE", "ID_CARD", "EMAIL", "LANDLINE", "BATCH_NO", "DATE"):
            rate = rule_rates.get(rule_name, 0.0)
            if rate >= 0.7:
                if rule_name == "DATE":
                    return ColumnDecision(col_index, header_str, "DATE_TIME", "FREE_TEXT", domain="NOTE", confidence=rate, reason=f"正则命中率 {rule_name}={rate}")
                return ColumnDecision(col_index, header_str, "DIRECT_ID", "TOKENIZE", prefix=rule_name, domain=f"DIRECT_{rule_name}", confidence=rate, reason=f"正则命中率 {rule_name}={rate}")

        # 2. 布尔/标志列硬保护（优先级高于品种/合格实体关键词）
        if header_str:
            hl = header_str.lower()
            if any(h in hl for h in FLAG_HEADER_HINTS) or _is_flag_values(sample_list):
                return ColumnDecision(
                    col_index, header_str, "FLAG", "KEEP", domain="FLAG",
                    confidence=0.95, reason="布尔/标志列保护（保留原枚举，不混入实体 Token）",
                )
        elif _is_flag_values(sample_list):
            return ColumnDecision(
                col_index, f"<COL_{col_index}>", "FLAG", "KEEP", domain="FLAG",
                confidence=0.9, reason="值域为二值标志（保留原枚举）",
            )

        # 3. 场景关键词加权匹配（高置信度优先）
        if header_str:
            hl = header_str.lower()
            # 区分组别与供应商（避免共撞 ORG 域）
            if self.org_group_hints and any(k in hl for k in self.org_group_hints):
                return ColumnDecision(
                    col_index, header_str, "ORG_SPACE", "TOKENIZE", prefix="GRP", domain="ORG_GRP",
                    confidence=0.95, reason="场景关键词匹配(内部组)",
                )
            if self.org_supplier_hints and any(k in hl for k in self.org_supplier_hints):
                return ColumnDecision(
                    col_index, header_str, "ORG_SPACE", "TOKENIZE", prefix="SUP", domain="ORG_SUP",
                    confidence=0.95, reason="场景关键词匹配(供应商/客户/厂)",
                )

            best_cat, best_w, best_kw = None, 0.0, ""
            for cat, kw_map in self.category_weights.items():
                for kw, w in kw_map.items():
                    if kw.lower() in hl and float(w) > best_w:
                        best_cat, best_w, best_kw = cat, float(w), kw
            if best_cat and best_w >= 0.8:
                return self._decision_from_category(col_index, header_str, best_cat, round(best_w, 2), f"场景加权关键词 '{best_kw}' ({best_w})")

        # 3.5 标识符/序号保护层（在数值分布画像判 NUMERIC_AMOUNT -> SCALE 之前拦截）
        if header_str:
            hl = header_str.lower()
            for kw in SENSITIVE_ID_CN_HINTS:
                if kw in hl:
                    return ColumnDecision(
                        col_index, header_str, "DIRECT_ID", "TOKENIZE", prefix="ID", domain="DIRECT_ID",
                        confidence=0.95, reason=f"通用敏感标识词保护 '{kw}'（禁止按金额 SCALE）",
                    )
            m_id = SENSITIVE_ID_EN_RE.search(header_str)
            if m_id:
                return ColumnDecision(
                    col_index, header_str, "DIRECT_ID", "TOKENIZE", prefix="ID", domain="DIRECT_ID",
                    confidence=0.95, reason=f"通用敏感标识词保护 '{m_id.group(0).strip()}'（禁止按金额 SCALE）",
                )
            for kw in STRUCTURAL_SEQ_CN_HINTS:
                if kw in hl:
                    return ColumnDecision(
                        col_index, header_str, "SEQ_ID", "KEEP", domain="SEQ_ID",
                        confidence=0.95, reason=f"通用结构/序号词保护 '{kw}'（不参与缩放）",
                    )
            m_seq = STRUCTURAL_SEQ_EN_RE.search(header_str)
            if m_seq:
                return ColumnDecision(
                    col_index, header_str, "SEQ_ID", "KEEP", domain="SEQ_ID",
                    confidence=0.95, reason=f"通用结构/序号词保护 '{m_seq.group(0).strip()}'（不参与缩放）",
                )

        shape_guard = _detect_id_shape_guard(sample_list)
        if shape_guard is not None:
            guard_action, guard_reason = shape_guard
            if guard_action == "TOKENIZE":
                return ColumnDecision(
                    col_index, header_str or f"<COL_{col_index}>", "DIRECT_ID", "TOKENIZE",
                    prefix="ID", domain="DIRECT_ID", confidence=0.9, reason=guard_reason,
                )
            return ColumnDecision(
                col_index, header_str or f"<COL_{col_index}>", "SEQ_ID", "KEEP",
                domain="SEQ_ID", confidence=0.9, reason=guard_reason,
            )

        # 4. 数值分布画像（解决如 "24-26累计" 隐含比率列的问题）
        prof = profile_samples(sample_list)
        if prof.numeric_count >= 3 and prof.numeric_ratio >= 0.7:
            if prof.in_unit_range_ratio >= 0.9:
                return ColumnDecision(
                    col_index, header_str or f"<COL_{col_index}>", "RATE_RATIO", "KEEP", domain="RATE_RATIO",
                    confidence=round(min(0.95, prof.in_unit_range_ratio), 2),
                    reason=f"数值分布画像：数值占比={prof.numeric_ratio:.0%}，[0,1]比率区间占比={prof.in_unit_range_ratio:.0%}",
                )
            return ColumnDecision(
                col_index, header_str or f"<COL_{col_index}>", "NUMERIC_AMOUNT", "SCALE", domain="NUMERIC_AMOUNT",
                confidence=round(prof.numeric_ratio, 2),
                reason=f"数值分布画像：数值占比={prof.numeric_ratio:.0%}，非常规[0,1]比率",
            )

        # 5. 可选语义模型评分 + rapidfuzz 模糊匹配
        if header_str:
            sem_scores = self.semantic_scorer.score(header_str)
            if sem_scores:
                sem_cat, sem_val = max(sem_scores.items(), key=lambda x: x[1])
                if sem_val >= 0.75:
                    return self._decision_from_category(col_index, header_str, sem_cat, round(sem_val, 2), f"语义模型评分 ({sem_val:.2f})")

            best_cat, best_score, best_kw = None, 0.0, ""
            for cat, kws in self.category_keywords.items():
                for kw in kws:
                    score = fuzz.partial_ratio(kw.lower(), header_str.lower())
                    if score > best_score:
                        best_cat, best_score, best_kw = cat, float(score), kw
            if best_cat and best_score >= self.fuzzy_threshold:
                return self._decision_from_category(col_index, header_str, best_cat, round(best_score / 100.0, 2), f"模糊匹配 '{best_kw}' ({best_score:.0f})")

        # 6. 未识别列：兜底走自由文本扫描（对公式自动跳过，对复合键做安全整词替换）
        return ColumnDecision(
            col_index, header_str or f"<COL_{col_index}>", "FREE_TEXT", "FREE_TEXT", domain="FREE_TEXT",
            confidence=0.5, reason="未明确识别，降级为自由文本兜底扫描",
        )

    def apply_neighbor_context(self, decisions: List[ColumnDecision]) -> List[ColumnDecision]:
        """利用相邻列上下文二次校准隐含比率列（如 '24-26累计' 邻接 '24年合格'）。"""
        for i, dec in enumerate(decisions):
            if dec.category in ("RATE_RATIO", "NUMERIC_AMOUNT", "FLAG", "SKIP_EMPTY"):
                continue
            header_hint = bool(
                YEAR_RANGE_RE.search(dec.header)
                or any(k in dec.header for k in ("累计", "综合", "均值", "汇总"))
            )
            if not header_hint:
                continue
            neighbors = []
            if i > 0:
                neighbors.append(decisions[i - 1])
            if i + 1 < len(decisions):
                neighbors.append(decisions[i + 1])
            if any(nb.category == "RATE_RATIO" for nb in neighbors):
                decisions[i] = ColumnDecision(
                    col_index=dec.col_index,
                    header=dec.header,
                    category="RATE_RATIO",
                    action="KEEP",
                    domain="RATE_RATIO",
                    confidence=0.88,
                    reason="相邻列上下文校准（时间跨度/累计词 + 邻接 RATE_RATIO 列）",
                )
        return decisions

    def _decision_from_category(self, col_index: int, header_str: str, category: str, confidence: float, reason: str) -> ColumnDecision:
        if category == "RATE_RATIO":
            return ColumnDecision(col_index, header_str, "RATE_RATIO", "KEEP", domain="RATE_RATIO", confidence=confidence, reason=reason)
        if category == "FLAG":
            return ColumnDecision(col_index, header_str, "FLAG", "KEEP", domain="FLAG", confidence=confidence, reason=f"{reason}（布尔标志保留原枚举）")
        if category == "NUMERIC_AMOUNT":
            return ColumnDecision(col_index, header_str, "NUMERIC_AMOUNT", "SCALE", domain="NUMERIC_AMOUNT", confidence=confidence, reason=reason)
        if category == "FREE_TEXT":
            return ColumnDecision(col_index, header_str, "FREE_TEXT", "TOKENIZE", prefix="NOTE", domain="NOTE", confidence=confidence, reason=f"{reason}（整格 NOTE 令牌化防明文攻击）")
        prefix = self.prefix_map.get(category, "ENT")
        domain = self.domain_map.get(category, category)
        return ColumnDecision(col_index, header_str, category, "TOKENIZE", prefix=prefix, domain=domain, confidence=confidence, reason=reason)
