"""Lightweight extension pack schema and rule-merging helpers (zero third-party dependencies)."""

from __future__ import annotations

from dataclasses import dataclass, field
from typing import Dict, FrozenSet, Sequence, Tuple


@dataclass(frozen=True)
class Pack:
    """Declarative industry or report-template rule pack mounted by core/."""

    name: str
    description: str = ""
    field_mapping: Dict[str, str] = field(default_factory=dict)
    field_routing: Dict[str, Tuple[str, str, str, str]] = field(default_factory=dict)
    preserved_headers: FrozenSet[str] = field(default_factory=frozenset)
    header_above_kv_labels: Tuple[str, ...] = ()
    category_prefix_map: Dict[str, str] = field(default_factory=dict)
    category_domain_map: Dict[str, str] = field(default_factory=dict)
    org_group_hints: Tuple[str, ...] = ()
    org_supplier_hints: Tuple[str, ...] = ()
    org_suffixes: Tuple[str, ...] = ()
    token_prefixes: Tuple[str, ...] = ()


@dataclass(frozen=True)
class MergedRules:
    """Merged rule view produced from an ordered sequence of Pack instances."""

    pack_names: Tuple[str, ...]
    field_mapping: Dict[str, str]
    field_routing: Dict[str, Tuple[str, str, str, str]]
    preserved_headers: FrozenSet[str]
    header_above_kv_labels: Tuple[str, ...]
    category_prefix_map: Dict[str, str]
    category_domain_map: Dict[str, str]
    org_group_hints: Tuple[str, ...]
    org_supplier_hints: Tuple[str, ...]
    org_suffixes: Tuple[str, ...]
    token_prefixes: Tuple[str, ...]


def _dedupe_tuple(items: Sequence[str]) -> Tuple[str, ...]:
    seen: set[str] = set()
    out: list[str] = []
    for item in items:
        if item not in seen:
            seen.add(item)
            out.append(item)
    return tuple(out)


def merge_packs(packs: Sequence[Pack]) -> MergedRules:
    """Merge packs in order; later packs override dict keys with the same name."""
    field_mapping: Dict[str, str] = {}
    field_routing: Dict[str, Tuple[str, str, str, str]] = {}
    preserved_headers: set[str] = set()
    header_above_kv_labels: list[str] = []
    category_prefix_map: Dict[str, str] = {}
    category_domain_map: Dict[str, str] = {}
    org_group_hints: list[str] = []
    org_supplier_hints: list[str] = []
    org_suffixes: list[str] = []
    token_prefixes: list[str] = []

    for pack in packs:
        field_mapping.update(pack.field_mapping)
        field_routing.update(pack.field_routing)
        preserved_headers.update(pack.preserved_headers)
        header_above_kv_labels.extend(pack.header_above_kv_labels)
        category_prefix_map.update(pack.category_prefix_map)
        category_domain_map.update(pack.category_domain_map)
        org_group_hints.extend(pack.org_group_hints)
        org_supplier_hints.extend(pack.org_supplier_hints)
        org_suffixes.extend(pack.org_suffixes)
        token_prefixes.extend(pack.token_prefixes)

    return MergedRules(
        pack_names=tuple(p.name for p in packs),
        field_mapping=field_mapping,
        field_routing=field_routing,
        preserved_headers=frozenset(preserved_headers),
        header_above_kv_labels=_dedupe_tuple(header_above_kv_labels),
        category_prefix_map=category_prefix_map,
        category_domain_map=category_domain_map,
        org_group_hints=_dedupe_tuple(org_group_hints),
        org_supplier_hints=_dedupe_tuple(org_supplier_hints),
        org_suffixes=_dedupe_tuple(org_suffixes),
        token_prefixes=_dedupe_tuple(token_prefixes),
    )
