"""数值乘性缩放模块（y = ax, a > 0），严格跳过 Excel 公式与错误值。"""

from __future__ import annotations

import math
import random
from typing import Optional


def sample_scale_factor(rng: Optional[random.Random] = None) -> float:
    """从 [0.23, 0.79] U [1.31, 4.87] 采样独立正缩放系数，避开 1.0 与整数值。"""
    generator = rng if rng is not None else random.SystemRandom()
    for _ in range(100):
        lo, hi = generator.choice(((0.23, 0.79), (1.31, 4.87)))
        candidate = round(generator.uniform(lo, hi), 4)
        if abs(candidate - 1.0) < 1e-6:
            continue
        if abs(candidate - round(candidate)) < 1e-6:
            continue
        return validate_scale_factor(candidate)
    return validate_scale_factor(1.7321)


def is_formula(value: object) -> bool:
    return isinstance(value, str) and value.startswith("=")


def is_excel_error(value: object) -> bool:
    return isinstance(value, str) and value.startswith("#")


def validate_scale_factor(factor: float) -> float:
    """校验乘性缩放系数必须为有限正数（a > 0），以保持比例与排序不变。"""
    if isinstance(factor, bool) or not isinstance(factor, (int, float)):
        raise ValueError("scale_factor must be a positive finite number")
    val = float(factor)
    if not math.isfinite(val) or val <= 0:
        raise ValueError(f"scale_factor must be finite and > 0, got {factor!r}")
    return val


def scale_value(value: object, factor: float, ndigits: int = 4) -> object:
    """对普通数值执行乘性缩放（y = a * x），公式、错误值、空值和文本保持原样。"""
    a = validate_scale_factor(factor)
    if value is None or isinstance(value, bool):
        return value
    if is_formula(value) or is_excel_error(value):
        return value
    if isinstance(value, (int, float)):
        return round(value * a, ndigits)
    return value


def inverse_scale_value(value: object, factor: float, ndigits: int = 4) -> object:
    """对已缩放数值执行可逆逆向还原（x = y / a），公式、错误值、空值和文本保持原样。"""
    a = validate_scale_factor(factor)
    if value is None or isinstance(value, bool):
        return value
    if is_formula(value) or is_excel_error(value):
        return value
    if isinstance(value, (int, float)):
        return round(value / a, ndigits)
    return value
