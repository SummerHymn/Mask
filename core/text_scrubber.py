"""自由文本与脏数据正则兜底扫描模块。"""

from __future__ import annotations

import json
import re
from dataclasses import dataclass, field
from pathlib import Path
from typing import Dict, Iterable, List, Optional, Tuple


DEFAULT_RULES_PATH = Path(__file__).resolve().parent.parent / "config" / "rules_default.json"


@dataclass
class ScrubResult:
    text: str
    hits: Dict[str, int] = field(default_factory=dict)

    @property
    def total_hits(self) -> int:
        return sum(self.hits.values())


class TextScrubber:
    """基于本地正则规则与自定义敏感词库的文本脱敏器。"""

    def __init__(
        self,
        rules_path: Optional[Path] = None,
        enabled_rules: Optional[Iterable[str]] = None,
        sensitive_words: Optional[Iterable[str]] = None,
        word_placeholder: str = "[SENSITIVE]",
    ) -> None:
        path = Path(rules_path) if rules_path else DEFAULT_RULES_PATH
        with path.open("r", encoding="utf-8") as f:
            config = json.load(f)

        raw_rules: Dict[str, dict] = config.get("regex_rules", {})
        if enabled_rules is not None:
            enabled_set = set(enabled_rules)
            raw_rules = {k: v for k, v in raw_rules.items() if k in enabled_set}

        self.compiled_rules: List[Tuple[str, re.Pattern[str], str]] = [
            (name, re.compile(spec["pattern"]), spec.get("placeholder", f"[{name}]"))
            for name, spec in raw_rules.items()
        ]
        self.word_placeholder = word_placeholder
        self.sensitive_words: List[str] = self._normalize_words(sensitive_words or [])

    @staticmethod
    def _normalize_words(words: Iterable[str]) -> List[str]:
        cleaned = {w.strip() for w in words if w and w.strip()}
        # 按长度倒序，防止短词先替换截断长词
        return sorted(cleaned, key=len, reverse=True)

    def scrub(self, text: object) -> ScrubResult:
        """对单段文本执行正则与敏感词扫描替换。"""
        if text is None:
            return ScrubResult(text="")
        current = str(text)
        if not current.strip():
            return ScrubResult(text=current)

        hits: Dict[str, int] = {}

        # 1. 先替换自定义敏感词（长词优先）
        if self.sensitive_words:
            word_hits = 0
            for word in self.sensitive_words:
                pattern = re.compile(re.escape(word))
                current, count = pattern.subn(self.word_placeholder, current)
                word_hits += count
            if word_hits:
                hits["SENSITIVE_WORD"] = word_hits

        # 2. 再执行内置正则规则
        for rule_name, pattern, placeholder in self.compiled_rules:
            current, count = pattern.subn(placeholder, current)
            if count:
                hits[rule_name] = hits.get(rule_name, 0) + count

        return ScrubResult(text=current, hits=hits)

    def detect_column_rule_rates(self, samples: Iterable[object]) -> Dict[str, float]:
        """对列抽样值统计各正则规则的命中率，辅助表头语义路由。"""
        non_empty = [str(s).strip() for s in samples if s is not None and str(s).strip()]
        if not non_empty:
            return {}
        total = len(non_empty)
        rates: Dict[str, float] = {}
        for rule_name, pattern, _ in self.compiled_rules:
            matched = sum(1 for val in non_empty if pattern.search(val))
            if matched:
                rates[rule_name] = round(matched / total, 4)
        return rates
