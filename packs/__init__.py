"""Extension pack registry and default mounting entry points for core/.

Future domain/template packs (e.g. English bank statement KV labels or custom
enterprise header aliases) can register a ``Pack`` instance without modifying
``core/``.
"""

from __future__ import annotations

from contextlib import contextmanager
from typing import Dict, Iterator, List, Optional, Sequence, Tuple, Union

from packs.base import MergedRules, Pack, merge_packs
from packs.generic_finance import PACK as GENERIC_FINANCE_PACK
from packs.pharma import PACK as PHARMA_PACK

__all__ = [
    "BUILTIN_PACKS",
    "DEFAULT_PACK_NAMES",
    "MergedRules",
    "Pack",
    "get_active_packs",
    "get_active_rules",
    "list_registered_packs",
    "load_packs",
    "merge_packs",
    "register_pack",
    "reset_active_packs",
    "set_active_packs",
    "use_packs",
]

BUILTIN_PACKS: Dict[str, Pack] = {
    GENERIC_FINANCE_PACK.name: GENERIC_FINANCE_PACK,
    PHARMA_PACK.name: PHARMA_PACK,
}

DEFAULT_PACK_NAMES: Tuple[str, ...] = ("generic_finance", "pharma")

_PACK_REGISTRY: Dict[str, Pack] = dict(BUILTIN_PACKS)
_ACTIVE_PACKS: List[Pack] = [_PACK_REGISTRY[name] for name in DEFAULT_PACK_NAMES]
_ACTIVE_RULES: MergedRules = merge_packs(_ACTIVE_PACKS)

PackSpec = Union[str, Pack]


def register_pack(pack: Pack, *, replace: bool = True) -> None:
    """Register a custom Pack by name."""
    if not replace and pack.name in _PACK_REGISTRY:
        raise ValueError(f"Pack already registered: {pack.name!r}")
    _PACK_REGISTRY[pack.name] = pack


def list_registered_packs() -> List[str]:
    """Return names of all currently registered packs."""
    return sorted(_PACK_REGISTRY.keys())


def _resolve_pack(item: PackSpec) -> Pack:
    if isinstance(item, Pack):
        return item
    if item not in _PACK_REGISTRY:
        raise KeyError(f"Unknown pack: {item!r} (registered: {list_registered_packs()})")
    return _PACK_REGISTRY[item]


def load_packs(specs: Optional[Sequence[PackSpec]] = None) -> List[Pack]:
    """Resolve an ordered list of packs (None -> default built-in packs; [] -> none)."""
    if specs is None:
        return [_PACK_REGISTRY[name] for name in DEFAULT_PACK_NAMES]
    return [_resolve_pack(item) for item in specs]


def set_active_packs(specs: Optional[Sequence[PackSpec]]) -> MergedRules:
    """Set the active packs used by core/ modules by default and return merged rules."""
    global _ACTIVE_PACKS, _ACTIVE_RULES
    resolved = load_packs(specs)
    _ACTIVE_PACKS = resolved
    _ACTIVE_RULES = merge_packs(resolved)
    return _ACTIVE_RULES


def reset_active_packs() -> MergedRules:
    """Restore the default active packs (generic_finance + pharma)."""
    return set_active_packs(None)


def get_active_packs() -> List[Pack]:
    """Return a shallow copy of the currently active Pack list."""
    return list(_ACTIVE_PACKS)


def get_active_rules() -> MergedRules:
    """Return the pre-merged rules for the currently active packs."""
    return _ACTIVE_RULES


@contextmanager
def use_packs(specs: Optional[Sequence[PackSpec]]) -> Iterator[MergedRules]:
    """Temporarily activate the given packs and restore the previous selection on exit."""
    prev_packs = list(_ACTIVE_PACKS)
    try:
        yield set_active_packs(specs)
    finally:
        set_active_packs(prev_packs)
