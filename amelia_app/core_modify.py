# -*- coding: utf-8 -*-
"""批量修正 extras 字段、隐藏/恢复 services。"""

from __future__ import annotations

import math
import re
from typing import Any, Iterable, List, Literal, Optional, Set, Tuple, Union

from .pricing import (
    RoundMode,
    apply_delta,
    apply_percent,
    apply_pressure,
    ensure_non_negative,
)
from .sql_io import SqlDump

ModifyMode = Literal["exact", "delta", "percent"]


def build_service_extra_tree(services: SqlDump, extras: SqlDump) -> List[dict]:
    """返回 [{service_idx, id, name, extras: [{extra_idx, id, name}]}]"""
    by_service: dict[Any, List[dict]] = {}
    for ei, erow in enumerate(extras.rows):
        sid = erow.get("serviceId")
        by_service.setdefault(sid, []).append(
            {
                "extra_idx": ei,
                "id": erow.get("id"),
                "name": erow.get("name") or "",
            }
        )
    tree: List[dict] = []
    for si, srow in enumerate(services.rows):
        sid = srow.get("id")
        tree.append(
            {
                "service_idx": si,
                "id": sid,
                "name": srow.get("name") or "",
                "extras": by_service.get(sid, []),
            }
        )
    return tree


def resolve_extra_indices(
    services: SqlDump,
    extras: SqlDump,
    selected_services: Set[int],
    selected_extras: Set[int],
    parent_select_all_children: bool,
) -> Set[int]:
    """selected_services: service row indices; selected_extras: extra row indices."""
    out: Set[int] = set(selected_extras)
    if parent_select_all_children:
        for si in selected_services:
            sid = services.rows[si].get("id")
            for ei, erow in enumerate(extras.rows):
                if _same_key(erow.get("serviceId"), sid):
                    out.add(ei)
    return out


def _same_key(a: Any, b: Any) -> bool:
    if a == b:
        return True
    if a is None or b is None:
        return False
    try:
        if int(float(a)) == int(float(b)):
            return True
    except (TypeError, ValueError):
        pass
    return str(a).strip() == str(b).strip()


def parse_decimal_input(raw: str, *, allow_percent: bool = False) -> float:
    s = raw.strip()
    if allow_percent:
        s = s.rstrip("%").strip()
    if not re.fullmatch(r"-?\d+(\.\d{1,2})?", s):
        raise ValueError(f"请输入最多两位小数的数值，收到: {raw!r}")
    return float(s)


def _to_float(val: Any) -> Optional[float]:
    if val is None:
        return None
    if isinstance(val, (int, float)) and not isinstance(val, bool):
        return float(val)
    if isinstance(val, str):
        try:
            return float(val.strip().replace(",", ""))
        except ValueError:
            return None
    return None


def apply_modification(
    extras: SqlDump,
    extra_indices: Iterable[int],
    field: str,
    mode: ModifyMode,
    raw_value: str,
    *,
    pressure: bool = False,
    pressure_mode: Optional[RoundMode] = None,
) -> List[str]:
    logs: List[str] = []
    if field not in extras.columns:
        raise ValueError(f"字段 {field!r} 不存在于 extras 表")

    for ei in extra_indices:
        row = extras.rows[ei]
        old = row.get(field)
        name = row.get("name", "")
        eid = row.get("id", ei)

        if mode == "exact":
            new_val: Any = raw_value
            if field in ("price", "maxQuantity", "duration", "position", "aggregatedPrice", "serviceId", "id"):
                try:
                    if "." in raw_value:
                        new_val = float(raw_value)
                    else:
                        new_val = int(raw_value)
                except ValueError:
                    new_val = raw_value
        else:
            base_f = _to_float(old)
            if base_f is None:
                logs.append(f"跳过 extra id={eid} name={name!r}: 字段 {field} 非数值 ({old!r})")
                continue
            if mode == "delta":
                delta = parse_decimal_input(raw_value)
                new_f = apply_delta(base_f, delta)
            else:
                pct = parse_decimal_input(raw_value, allow_percent=True)
                new_f = apply_percent(base_f, pct)
                if not pressure:
                    new_f = math.floor(new_f * 100) / 100.0

            if pressure:
                if pressure_mode is None:
                    raise ValueError("启用压力价位时必须选择取整方式")
                new_f = apply_pressure(new_f, pressure_mode)
            ensure_non_negative(new_f, f"extra id={eid} name={name!r}")
            new_val = new_f if field == "price" else (int(new_f) if new_f == int(new_f) else new_f)

        row[field] = new_val
        logs.append(f"修正 extra id={eid} name={name!r}: {field} {old!r} -> {new_val!r}")

    return logs


def apply_hide_restore(
    services: SqlDump,
    service_indices: Iterable[int],
    *,
    hide: bool,
) -> List[str]:
    logs: List[str] = []
    val = 0 if hide else 1
    action = "隐藏" if hide else "恢复"
    for si in service_indices:
        row = services.rows[si]
        old = row.get("show")
        row["show"] = val
        logs.append(
            f"{action} service id={row.get('id')} name={row.get('name')!r}: show {old!r} -> {val}"
        )
    return logs
