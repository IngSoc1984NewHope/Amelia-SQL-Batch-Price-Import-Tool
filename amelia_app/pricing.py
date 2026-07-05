# -*- coding: utf-8 -*-
"""压力价位（个位为 9）取整工具。"""

from __future__ import annotations

import math
from typing import Literal

RoundMode = Literal["down", "up", "nearest"]


def apply_delta(base: float, delta: float) -> float:
    return base + delta


def apply_percent(base: float, pct: float) -> float:
    return base * (1.0 + pct / 100.0)


def pressure_down(value: float) -> float:
    if value < 0:
        raise ValueError(f"压力价位向下取整后结果为负: {value}")
    iv = int(math.floor(value))
    candidate = (iv // 10) * 10 + 9
    if candidate > iv:
        candidate -= 10
    if candidate < 0:
        raise ValueError(f"压力价位向下取整后结果为负: {value}")
    return float(candidate)


def pressure_up(value: float) -> float:
    if value < 0:
        raise ValueError(f"压力价位向上取整后结果为负: {value}")
    iv = int(math.ceil(value)) if value != int(value) else int(value)
    candidate = (iv // 10) * 10 + 9
    if candidate < iv:
        candidate += 10
    return float(candidate)


def pressure_nearest(value: float) -> float:
    if value < 0:
        raise ValueError(f"压力价位相邻取整后结果为负: {value}")
    d = pressure_down(value)
    u = pressure_up(value)
    if abs(value - d) <= abs(u - value):
        return d
    return u


def apply_pressure(value: float, mode: RoundMode) -> float:
    if mode == "down":
        return pressure_down(value)
    if mode == "up":
        return pressure_up(value)
    return pressure_nearest(value)


def ensure_non_negative(value: float, context: str = "") -> float:
    if value < 0:
        raise ValueError(f"计算结果为负{(' (' + context + ')') if context else ''}: {value}")
    return value
