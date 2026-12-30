"""高相似实体模糊匹配警示器（只警示疑似笔误/重复，不自动合并）。"""

from __future__ import annotations

import re
from dataclasses import dataclass
from functools import lru_cache
from typing import Iterable, List, Optional, Sequence, Tuple

from rapidfuzz import fuzz

from packs import get_active_rules


@lru_cache(maxsize=16)
def _compile_suffix_re(suffixes: Tuple[str, ...]) -> Optional[re.Pattern[str]]:
    if not suffixes:
        return None
    return re.compile(
        "(?:" + "|".join(re.escape(s) for s in sorted(suffixes, key=len, reverse=True)) + ")$"
    )


COMMON_ORG_SUFFIXES: Tuple[str, ...] = get_active_rules().org_suffixes

SUFFIX_RE = _compile_suffix_re(COMMON_ORG_SUFFIXES)


@dataclass
class FuzzyAlert:
    category: str
    entity_a: str
    entity_b: str
    similarity: float


def normalize_entity(name: str, suffixes: Optional[Sequence[str]] = None) -> str:
    """去除空白及常见企业/组织后缀，提取核心字号用于相似度比对。"""
    s = re.sub(r"\s+", "", name.strip())
    active_suffixes = get_active_rules().org_suffixes if suffixes is None else tuple(suffixes)
    pattern = _compile_suffix_re(active_suffixes)
    if pattern is None:
        return s
    return pattern.sub("", s) or s


def find_similar_entities(
    category: str,
    entities: Iterable[str],
    threshold: float = 88.0,
) -> List[FuzzyAlert]:
    """在同一实体域内扫描高度相似但字面不同的条目，返回疑似笔误警示列表。"""
    unique = sorted({e.strip() for e in entities if e and e.strip()})
    normed = [(e, normalize_entity(e)) for e in unique]
    alerts: List[FuzzyAlert] = []

    for i in range(len(normed)):
        raw_a, na = normed[i]
        len_a = len(na)
        if len_a < 3:
            continue
        for j in range(i + 1, len(normed)):
            raw_b, nb = normed[j]
            len_b = len(nb)
            if len_b < 3:
                continue
            # P1-3 长度上界剪枝：Indel ratio ≤ 200*min(la,lb)/(la+lb)；上界严格低于阈值时不可能命中
            if 200.0 * min(len_a, len_b) / (len_a + len_b) < threshold - 1e-9:
                continue
            score = float(fuzz.ratio(na, nb))
            if score >= threshold:
                alerts.append(
                    FuzzyAlert(
                        category=category,
                        entity_a=raw_a,
                        entity_b=raw_b,
                        similarity=round(score, 1),
                    )
                )
    return alerts
