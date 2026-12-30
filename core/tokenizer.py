"""语义前缀短 Token 生成与替换模块（含非实体占位符白名单）。"""

from __future__ import annotations

from core.vault import Vault


# 非实体占位符白名单：直接保留原值，不占 Token 序号、不污染供应商/品种计数
PLACEHOLDER_WHITELIST = frozenset({
    "/",
    "\\",
    "-",
    "—",
    "–",
    "无",
    "暂无",
    "未知",
    "全部客户",
    "全部",
    "合计",
    "总计",
    "小计",
    "剔除",
})


class Tokenizer:
    """基于本地 Vault 的实体令牌化器，自动规范化首尾空白并跳过非实体占位符。"""

    def __init__(self, vault: Vault) -> None:
        self.vault = vault

    def tokenize(self, category: str, value: object, prefix: str) -> object:
        if value is None:
            return None
        if isinstance(value, str):
            norm = value.strip()
            if (
                not norm
                or norm.startswith("#")
                or norm.startswith("=")
                or norm in PLACEHOLDER_WHITELIST
            ):
                return value
            return self.vault.get_or_create_token(category, norm, prefix)
        return self.vault.get_or_create_token(category, str(value).strip(), prefix)
