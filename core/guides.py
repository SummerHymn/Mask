"""阅读指引防泄密闸门、语义角色推断与只读 vault 枚举（自 core.pipeline 拆出；第一刀只搬位置，行为逐字不变）。"""

from __future__ import annotations

from typing import Dict, List, Tuple

from core.classifier import ColumnDecision
from core.vault import Vault


def _collect_emitted_token_prefixes(vault: Vault) -> List[str]:
    """从 vault.db 动态枚举已发放的非表头 Token 前缀（如 DRUG / SUP / NOTE）。"""
    rows = vault.conn.execute(
        "SELECT DISTINCT token FROM token_map WHERE domain != '__HEADER__'"
    ).fetchall()
    prefixes: set[str] = set()
    for (tok,) in rows:
        if not isinstance(tok, str) or "_" not in tok:
            continue
        pref, _, seq = tok.rpartition("_")
        if pref and seq.isdigit():
            prefixes.add(pref)
    return sorted(prefixes)


def _load_scale_group_labels(vault: Vault) -> Dict[str, str]:
    """仅读取 column_key -> group_id（严禁读取或暴露具体数值缩放系数 k）。"""
    rows = vault.conn.execute("SELECT column_key, group_id FROM numeric_scale").fetchall()
    return {k: (g or "-") for k, g in rows}


def _infer_semantic_role(
    dec: ColumnDecision,
    skeleton: str,
    referenced_in_sum: bool,
) -> Tuple[str, str]:
    """返回脱敏安全 (抽象语义角色, 禁止操作)。"""
    if dec.category == "FLAG":
        return "布尔标志", "求均值 / 求和"
    if dec.domain == "NOTE":
        return "自由备注", "语义猜测 / 数值运算"
    if dec.action == "TOKENIZE":
        return "实体维度", "数值运算 / 猜测原名"
    if dec.category == "DATE":
        return "时间字段", "直接相加"
    if dec.category == "RATE_RATIO" or (dec.action == "KEEP" and "/" in skeleton):
        return "派生比率", "直接 SUM / 简单平均（须加权）"
    if dec.action == "SCALE":
        if "SUM(" in skeleton.upper():
            return "汇总量", "跨组相加 / 当作真实绝对值"
        if "*" in skeleton:
            return "乘积指标", "跨组相加 / 重复乘系数"
        if "/" in skeleton:
            return "派生指标", "跨组相加 / 二次缩放"
        if referenced_in_sum:
            return "分项量", "跨组相加 / 当作真实绝对值"
        return "数值指标", "跨组相加 / 当作真实绝对值"
    return "保留指标", "将 NO_DATA 当 0"


def scrub_guide_leaks(
    guide_text: str,
    raw_values: List[str],
    scale_factors: List[float],
) -> Tuple[str, int]:
    """反向泄密闸门：扫描 howtoread_llm.md 中是否误含原始实体值或具体缩放系数 k。"""
    hits = 0
    cleaned = guide_text
    # 长词优先过滤，忽略单字符或纯数字短串
    candidates = sorted(
        {
            s.strip()
            for s in raw_values
            if isinstance(s, str) and len(s.strip()) >= 2 and not s.strip().isdigit()
        },
        key=len,
        reverse=True,
    )
    for raw in candidates:
        if raw in cleaned:
            hits += cleaned.count(raw)
            cleaned = cleaned.replace(raw, "[REDACTED]")
    for f in scale_factors:
        f_str = str(round(float(f), 4))
        if len(f_str) >= 4 and f_str in cleaned:
            hits += cleaned.count(f_str)
            cleaned = cleaned.replace(f_str, "[REDACTED]")
    return cleaned, hits
