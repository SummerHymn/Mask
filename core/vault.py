"""本地 SQLite 双向映射库（V0.4 Phase 1 修复：严格域隔离 + 全局唯一 Token + Prefix 归属校验）。"""

from __future__ import annotations

import sqlite3
from contextlib import contextmanager
from pathlib import Path
from typing import Dict, Optional


TOKEN_SEPARATOR = "_"


def _validate_domain(domain: object) -> str:
    """校验并返回规范化 domain；缺失、非字符串或空白字符串均抛出 ValueError。"""
    if not isinstance(domain, str):
        raise ValueError("domain must be a non-empty string")
    norm = domain.strip()
    if not norm:
        raise ValueError("domain must be a non-empty string")
    return norm


def _validate_prefix(prefix: object) -> str:
    """校验并返回 token prefix；必须为非空字符串且不含空白字符。"""
    if not isinstance(prefix, str):
        raise ValueError("prefix must be a non-empty string")
    norm = prefix.strip()
    if not norm or any(ch.isspace() for ch in norm):
        raise ValueError(f"prefix must not be empty or contain whitespace, got {prefix!r}")
    return norm


def _extract_prefix(token: str) -> str:
    if "_" in token:
        return token.rpartition("_")[0]
    return token


class Vault:
    """持久化存储域隔离且全局 Token 唯一的 (domain, raw_value) <-> token 映射及数值缩放系数。"""

    def __init__(self, db_path: Path | str) -> None:
        self.db_path = Path(db_path)
        self.db_path.parent.mkdir(parents=True, exist_ok=True)
        self.conn = sqlite3.connect(str(self.db_path))
        self._batch_depth = 0
        self._tok_cache: Dict[tuple[str, str], str] = {}
        self._prefix_cache: Dict[str, tuple[str, int]] = {}
        self._init_schema()

    def _table_columns(self, table_name: str) -> set[str]:
        rows = self.conn.execute(f"PRAGMA table_info({table_name})").fetchall()
        return {row[1] for row in rows}

    def _has_global_unique_token(self) -> bool:
        """检查 token_map 是否存在单列 token 的 UNIQUE 索引。"""
        idx_rows = self.conn.execute("PRAGMA index_list(token_map)").fetchall()
        for row in idx_rows:
            idx_name, is_unique = row[1], row[2]
            if not is_unique:
                continue
            info = self.conn.execute(f"PRAGMA index_info('{idx_name}')").fetchall()
            cols = [c[2] for c in info]
            if cols == ["token"]:
                return True
        return False

    def _init_schema(self) -> None:
        token_cols = self._table_columns("token_map")
        if token_cols and "domain" not in token_cols and "category" in token_cols:
            # 平滑迁移 V0.2 旧表（category -> domain，强制 GLOBAL UNIQUE(token)）
            dup = self.conn.execute(
                "SELECT token, COUNT(*) c FROM token_map GROUP BY token HAVING c > 1 LIMIT 1"
            ).fetchone()
            if dup:
                raise ValueError(f"Cannot migrate legacy token_map: duplicate token {dup[0]!r}")
            self.conn.execute(
                """
                CREATE TABLE token_map_new (
                    domain TEXT NOT NULL,
                    raw_value TEXT NOT NULL,
                    token TEXT NOT NULL UNIQUE,
                    PRIMARY KEY (domain, raw_value)
                )
                """
            )
            self.conn.execute(
                """
                INSERT INTO token_map_new (domain, raw_value, token)
                SELECT category, raw_value, token FROM token_map
                """
            )
            self.conn.execute("DROP TABLE token_map")
            self.conn.execute("ALTER TABLE token_map_new RENAME TO token_map")
        elif token_cols and "domain" in token_cols and not self._has_global_unique_token():
            # 平滑迁移 Phase 1 早期表（UNIQUE(domain, token) -> 全局 UNIQUE(token)）
            dup = self.conn.execute(
                "SELECT token, COUNT(*) c FROM token_map GROUP BY token HAVING c > 1 LIMIT 1"
            ).fetchone()
            if dup:
                raise ValueError(f"Cannot enforce global UNIQUE(token): duplicate token {dup[0]!r}")
            self.conn.execute(
                """
                CREATE TABLE token_map_new (
                    domain TEXT NOT NULL,
                    raw_value TEXT NOT NULL,
                    token TEXT NOT NULL UNIQUE,
                    PRIMARY KEY (domain, raw_value)
                )
                """
            )
            self.conn.execute(
                """
                INSERT INTO token_map_new (domain, raw_value, token)
                SELECT domain, raw_value, token FROM token_map
                """
            )
            self.conn.execute("DROP TABLE token_map")
            self.conn.execute("ALTER TABLE token_map_new RENAME TO token_map")
        else:
            self.conn.execute(
                """
                CREATE TABLE IF NOT EXISTS token_map (
                    domain TEXT NOT NULL,
                    raw_value TEXT NOT NULL,
                    token TEXT NOT NULL UNIQUE,
                    PRIMARY KEY (domain, raw_value)
                )
                """
            )

        seq_cols = self._table_columns("prefix_seq")
        if seq_cols and "domain" not in seq_cols:
            # 旧版 prefix_seq(prefix, last_idx) -> 新版 prefix_seq(prefix, domain, last_idx)
            self._rebuild_prefix_seq()
        elif seq_cols and "prefix" in seq_cols:
            # 检查主键是否为 prefix 单列（若旧 Phase 1 是 (domain, prefix) 复合主键，统一重建）
            pk_cols = [
                row[1]
                for row in sorted(
                    self.conn.execute("PRAGMA table_info(prefix_seq)").fetchall(),
                    key=lambda r: r[5],
                )
                if row[5] > 0
            ]
            if pk_cols != ["prefix"]:
                self._rebuild_prefix_seq()
        else:
            self.conn.execute(
                """
                CREATE TABLE IF NOT EXISTS prefix_seq (
                    prefix TEXT PRIMARY KEY,
                    domain TEXT NOT NULL,
                    last_idx INTEGER NOT NULL
                )
                """
            )

        self.conn.execute(
            """
            CREATE TABLE IF NOT EXISTS numeric_scale (
                column_key TEXT PRIMARY KEY,
                scale_factor REAL NOT NULL,
                group_id TEXT
            )
            """
        )
        scale_cols = self._table_columns("numeric_scale")
        if scale_cols and "group_id" not in scale_cols:
            # 平滑迁移 V0.4 旧表：补加可空 group_id 列
            self.conn.execute("ALTER TABLE numeric_scale ADD COLUMN group_id TEXT")
        self.conn.execute(
            """
            CREATE TABLE IF NOT EXISTS header_columns (
                sheet_name TEXT NOT NULL,
                col_index INTEGER NOT NULL,
                col_token TEXT NOT NULL,
                raw_header TEXT NOT NULL,
                PRIMARY KEY (sheet_name, col_index)
            )
            """
        )
        self.conn.commit()

    def _rebuild_prefix_seq(self) -> None:
        self.conn.execute(
            """
            CREATE TABLE prefix_seq_new (
                prefix TEXT PRIMARY KEY,
                domain TEXT NOT NULL,
                last_idx INTEGER NOT NULL
            )
            """
        )
        rows = self.conn.execute("SELECT domain, token FROM token_map").fetchall()
        prefix_owner: Dict[str, str] = {}
        max_seq: Dict[str, int] = {}
        for dom, tok in rows:
            if "_" in tok:
                pref, _, idx_str = tok.rpartition("_")
                if idx_str.isdigit():
                    existing_dom = prefix_owner.get(pref)
                    if existing_dom is not None and existing_dom != dom:
                        raise ValueError(
                            f"Cannot migrate prefix_seq: prefix {pref!r} used by multiple domains ({existing_dom!r}, {dom!r})"
                        )
                    prefix_owner[pref] = dom
                    idx_val = int(idx_str)
                    if idx_val > max_seq.get(pref, 0):
                        max_seq[pref] = idx_val
        for pref, idx_val in max_seq.items():
            self.conn.execute(
                "INSERT INTO prefix_seq_new (prefix, domain, last_idx) VALUES (?, ?, ?)",
                (pref, prefix_owner[pref], idx_val),
            )
        self.conn.execute("DROP TABLE prefix_seq")
        self.conn.execute("ALTER TABLE prefix_seq_new RENAME TO prefix_seq")

    def _next_token(self, domain: str, prefix: str) -> str:
        """按全局唯一 prefix 单调递增生成短 Token；同一 prefix 禁止被多个 domain 复用。"""
        row = self.conn.execute(
            "SELECT domain, last_idx FROM prefix_seq WHERE prefix = ?",
            (prefix,),
        ).fetchone()
        if row:
            owner_domain, last_idx = row
            if owner_domain != domain:
                raise ValueError(
                    f"prefix {prefix!r} is already bound to domain {owner_domain!r}; cannot reuse in domain {domain!r}"
                )
            next_idx = last_idx + 1
        else:
            next_idx = 1
        self.conn.execute(
            "INSERT OR REPLACE INTO prefix_seq (prefix, domain, last_idx) VALUES (?, ?, ?)",
            (prefix, domain, next_idx),
        )
        return f"{prefix}{TOKEN_SEPARATOR}{next_idx:03d}"

    def _next_token_batched(self, domain: str, prefix: str) -> str:
        """批量模式下的发号：内存缓存各 prefix 的归属与游标，写入立即 execute 但延迟到整批提交。"""
        state = self._prefix_cache.get(prefix)
        if state is None:
            row = self.conn.execute(
                "SELECT domain, last_idx FROM prefix_seq WHERE prefix = ?",
                (prefix,),
            ).fetchone()
            if row:
                state = (row[0], row[1])
        if state is not None:
            owner_domain, last_idx = state
            if owner_domain != domain:
                raise ValueError(
                    f"prefix {prefix!r} is already bound to domain {owner_domain!r}; cannot reuse in domain {domain!r}"
                )
            next_idx = last_idx + 1
        else:
            next_idx = 1
        self.conn.execute(
            "INSERT OR REPLACE INTO prefix_seq (prefix, domain, last_idx) VALUES (?, ?, ?)",
            (prefix, domain, next_idx),
        )
        self._prefix_cache[prefix] = (domain, next_idx)
        return f"{prefix}{TOKEN_SEPARATOR}{next_idx:03d}"

    def _commit(self) -> None:
        """默认单条调用即提交；整批事务模式内延迟到 commit_batch()。"""
        if not self._batch_depth:
            self.conn.commit()

    def encode(self, domain: str, raw_value: str, prefix: Optional[str] = None) -> str:
        """按 domain 隔离编码 raw_value -> 全局唯一 token；同域幂等，跨域禁止撞 prefix。"""
        dom = _validate_domain(domain)
        if raw_value is None:
            raise ValueError("raw_value must not be None")

        if self._batch_depth:
            key = (dom, raw_value)
            cached = self._tok_cache.get(key)
            if cached is not None:
                return cached
            row = self.conn.execute(
                "SELECT token FROM token_map WHERE domain = ? AND raw_value = ?",
                key,
            ).fetchone()
            if row:
                self._tok_cache[key] = row[0]
                return row[0]
            tok_prefix = _validate_prefix(prefix) if prefix is not None else _validate_prefix(dom)
            token = self._next_token_batched(dom, tok_prefix)
            self.conn.execute(
                "INSERT INTO token_map (domain, raw_value, token) VALUES (?, ?, ?)",
                (dom, raw_value, token),
            )
            self._tok_cache[key] = token
            return token

        row = self.conn.execute(
            "SELECT token FROM token_map WHERE domain = ? AND raw_value = ?",
            (dom, raw_value),
        ).fetchone()
        if row:
            return row[0]

        tok_prefix = _validate_prefix(prefix) if prefix is not None else _validate_prefix(dom)
        token = self._next_token(dom, tok_prefix)
        self.conn.execute(
            "INSERT INTO token_map (domain, raw_value, token) VALUES (?, ?, ?)",
            (dom, raw_value, token),
        )
        self.conn.commit()
        return token

    def decode(self, domain: str, token: str) -> str:
        """仅在指定 domain 内反查 token -> raw_value；未命中抛出 KeyError。"""
        dom = _validate_domain(domain)
        row = self.conn.execute(
            "SELECT raw_value FROM token_map WHERE domain = ? AND token = ?",
            (dom, token),
        ).fetchone()
        if not row:
            raise KeyError(f"Token {token!r} not found in domain {dom!r}")
        return row[0]

    def get_or_create_token(self, category: str, raw_value: str, prefix: str) -> str:
        """兼容旧调用接口：内部委派给域隔离的 encode()。"""
        return self.encode(domain=category, raw_value=raw_value, prefix=prefix)

    def get_or_create_scale(
        self,
        column_key: str,
        default_factor: float,
        group_id: Optional[str] = None,
    ) -> float:
        """获取或记录某数值列的乘性缩放系数（可选记录所属缩放组 group_id）。"""
        row = self.conn.execute(
            "SELECT scale_factor, group_id FROM numeric_scale WHERE column_key = ?",
            (column_key,),
        ).fetchone()
        if row:
            existing_factor, existing_group = float(row[0]), row[1]
            if group_id is not None and existing_group is None:
                self.conn.execute(
                    "UPDATE numeric_scale SET group_id = ? WHERE column_key = ?",
                    (group_id, column_key),
                )
                self._commit()
            return existing_factor

        self.conn.execute(
            "INSERT INTO numeric_scale (column_key, scale_factor, group_id) VALUES (?, ?, ?)",
            (column_key, float(default_factor), group_id),
        )
        self._commit()
        return float(default_factor)

    def record_header_column(
        self,
        sheet_name: str,
        col_index: int,
        col_token: str,
        raw_header: str,
    ) -> None:
        """按工作表与 1-based 列号记录原始表头与 COL_XX 对应关系（允许同行重名表头）。"""
        self.conn.execute(
            """
            INSERT OR REPLACE INTO header_columns (sheet_name, col_index, col_token, raw_header)
            VALUES (?, ?, ?, ?)
            """,
            (sheet_name, int(col_index), col_token, raw_header),
        )
        self._commit()

    def get_reverse_map(self, domain: Optional[str] = None) -> Dict[str, str]:
        """导出 token -> raw_value 映射字典；全局导出时若发现重复 token 显式报错。"""
        if domain is not None:
            dom = _validate_domain(domain)
            rows = self.conn.execute(
                "SELECT token, raw_value FROM token_map WHERE domain = ?",
                (dom,),
            ).fetchall()
        else:
            rows = self.conn.execute("SELECT token, raw_value FROM token_map").fetchall()
        result: Dict[str, str] = {}
        for token, raw in rows:
            if token in result:
                raise ValueError(f"Duplicate token {token!r} detected in global reverse map")
            result[token] = raw
        return result

    def close(self) -> None:
        self.conn.close()

    def begin_batch(self) -> None:
        """开启整批事务模式：encode/get_or_create_scale 延迟提交，由调用方一次 commit 或 rollback；默认模式语义不变。"""
        if self._batch_depth:
            raise RuntimeError("nested Vault batch is not supported")
        self._batch_depth = 1
        self._tok_cache = {}
        self._prefix_cache = {}

    def commit_batch(self) -> None:
        """提交整批事务并退出批量模式（仅在整次运行成功后调用）；提交失败则尝试回滚后原样抛出。"""
        if not self._batch_depth:
            raise RuntimeError("no active Vault batch")
        try:
            self.conn.commit()
        except BaseException:
            try:
                self.conn.rollback()
            finally:
                self._batch_depth = 0
                self._tok_cache = {}
                self._prefix_cache = {}
            raise
        self._batch_depth = 0
        self._tok_cache = {}
        self._prefix_cache = {}

    def rollback_batch(self) -> None:
        """回滚整批事务并退出批量模式（未开启批量模式时为空操作）。"""
        if not self._batch_depth:
            return
        try:
            self.conn.rollback()
        finally:
            self._batch_depth = 0
            self._tok_cache = {}
            self._prefix_cache = {}

    @contextmanager
    def batch(self):
        """整批原子上下文：正常退出时一次提交；块内任何异常整批回滚后原样抛出。不支持嵌套。"""
        self.begin_batch()
        try:
            yield self
        except BaseException:
            self.rollback_batch()
            raise
        else:
            self.commit_batch()

    def __enter__(self) -> "Vault":
        return self

    def __exit__(self, exc_type, exc, tb) -> None:
        try:
            if self._batch_depth:
                self.rollback_batch()
        finally:
            self.close()
