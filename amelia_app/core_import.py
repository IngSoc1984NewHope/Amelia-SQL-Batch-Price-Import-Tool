# -*- coding: utf-8 -*-
"""按报价 Excel 导入并更新 Amelia SQL（逻辑同 B_Imp.py）。"""

from __future__ import annotations

import re
from pathlib import Path
from typing import Any, Callable, Dict, List, Optional, Set

from openpyxl import load_workbook
from openpyxl.worksheet.worksheet import Worksheet

from .sql_io import SqlDump, TABLE_EXTRAS, TABLE_SERVICES

SP_NAMES = frozenset({"Screen Protector", "Screen Protector (Privacy or Premium)"})

NEW_SERVICE_COLOR = "#1788FB"
NEW_SERVICE_SETTINGS = (
    '{"payments":{"paymentLinks":{"enabled":false,"changeBookingStatus":false,'
    '"redirectUrl":null}},"zoom":{"enabled":false},"lessonSpace":{"enabled":false},'
    '"activation":{"version":"7.4.3"},"general":{"minimumTimeRequirementPriorToCanceling":null,'
    '"minimumTimeRequirementPriorToRescheduling":null},"googleMeet":{"enabled":false}}'
)
NEW_SERVICE_CUSTOM_PRICING = '{"enabled":false,"durations":{}}'


class Log:
    def __init__(self) -> None:
        self.lines: List[str] = []

    def write(self, msg: str) -> None:
        self.lines.append(msg)

    def flush(self, path: Path) -> None:
        path.write_text("\n".join(self.lines) + "\n", encoding="utf-8")


CategoryPrompt = Callable[[str, str], Any]


def _norm_str(v: Any) -> Optional[str]:
    if v is None:
        return None
    if isinstance(v, str):
        s = v.strip()
        return s if s else None
    return str(v).strip() or None


def _cell_numeric_value(v: Any) -> Optional[float]:
    if v is None:
        return None
    if isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        if isinstance(v, float) and (v != v):
            return None
        if v == 0:
            return None
        return float(v)
    if isinstance(v, str):
        s = v.strip()
        if not s:
            return None
        try:
            x = float(s.replace(",", ""))
        except ValueError:
            return None
        if x == 0:
            return None
        return x
    return None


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


def _find_sp_id(services: SqlDump, extras: SqlDump, log: Log) -> Any:
    for i, row in enumerate(extras.rows):
        if _norm_str(row.get("name")) == "Screen Protector":
            sid = row.get("serviceId")
            log.write(f"选用 extras 行 {i + 1} name=Screen Protector，serviceId={sid}")
            break
    else:
        raise RuntimeError("adh_amelia_extras 中未找到 name 为 Screen Protector 的行")

    for j, srow in enumerate(services.rows):
        if _same_key(srow.get("id"), sid):
            spid = srow.get("categoryId")
            log.write(f"对应 services 行 {j + 1} id={sid}，categoryId(SPId)={spid}")
            return spid
    raise RuntimeError(f"adh_amelia_services 中不存在 id 与 serviceId={sid} 一致的行")


def _all_category_ids(services: SqlDump) -> Set[Any]:
    out: Set[Any] = set()
    for row in services.rows:
        v = row.get("categoryId")
        if v is not None and v != "":
            out.add(v)
    return out


def _max_id(dump: SqlDump) -> int:
    mx = 0
    for row in dump.rows:
        v = row.get("id")
        if isinstance(v, (int, float)) and not isinstance(v, bool):
            if int(v) == v:
                mx = max(mx, int(v))
    return mx


def _max_position_services_by_category(services: SqlDump, category_id: Any) -> int:
    mx = 0
    for row in services.rows:
        if _same_key(row.get("categoryId"), category_id):
            pv = row.get("position")
            if isinstance(pv, (int, float)) and not isinstance(pv, bool):
                if int(pv) == pv:
                    mx = max(mx, int(pv))
    return mx


def _max_position_extras_by_service(extras: SqlDump, service_id: Any) -> int:
    mx = 0
    for row in extras.rows:
        if _same_key(row.get("serviceId"), service_id):
            pv = row.get("position")
            if isinstance(pv, (int, float)) and not isinstance(pv, bool):
                if int(pv) == pv:
                    mx = max(mx, int(pv))
    return mx


def _find_service_indices(
    services: SqlDump,
    row_name: str,
    *,
    category_must_equal: bool,
    match_category: Any,
    sp_id: Any,
) -> List[int]:
    out: List[int] = []
    for i, row in enumerate(services.rows):
        if _norm_str(row.get("name")) != row_name:
            continue
        cid = row.get("categoryId")
        if category_must_equal:
            if _same_key(cid, match_category):
                out.append(i)
        else:
            if not _same_key(cid, sp_id):
                out.append(i)
    return out


def _find_extra_index(
    extras: SqlDump, service_id: Any, extra_name: str
) -> Optional[int]:
    for i, row in enumerate(extras.rows):
        if not _same_key(row.get("serviceId"), service_id):
            continue
        if _norm_str(row.get("name")) == extra_name:
            return i
    return None


def _validate_category_input(raw: str, valid: Set[Any]) -> Any:
    raw = raw.strip()
    if not raw or not re.fullmatch(r"-?\d+", raw):
        raise ValueError(f"categoryId 必须为纯数值，收到: {raw!r}")
    val_int = int(raw)
    for x in valid:
        try:
            if int(float(x)) == val_int:
                return x
        except (TypeError, ValueError):
            continue
    raise ValueError(f"categoryId={val_int} 在 adh_amelia_services 的 categoryId 中不存在")


def _blank_row(columns: List[str]) -> Dict[str, Any]:
    return {c: None for c in columns}


def _append_service_row(
    services: SqlDump,
    *,
    new_id: int,
    name: str,
    category_id: Any,
    position: int,
) -> None:
    row = _blank_row(services.columns)
    row["id"] = new_id
    row["name"] = name
    row["color"] = NEW_SERVICE_COLOR
    row["price"] = 0
    row["status"] = "visible"
    row["categoryId"] = category_id
    row["minCapacity"] = 1
    row["maxCapacity"] = 10
    row["duration"] = 3600
    row["bringingAnyone"] = 1
    row["priority"] = "least_expensive"
    row["position"] = position
    row["show"] = 1
    row["aggregatedPrice"] = 1
    row["settings"] = NEW_SERVICE_SETTINGS
    row["recurringCycle"] = "disabled"
    row["recurringSub"] = "future"
    row["recurringPayment"] = 0
    row["depositPayment"] = "disabled"
    row["depositPerPerson"] = 1
    row["deposit"] = 0
    row["fullPayment"] = 0
    row["mandatoryExtra"] = 0
    row["customPricing"] = NEW_SERVICE_CUSTOM_PRICING
    services.append_row(row)


def _append_extra_row(
    extras: SqlDump,
    *,
    new_id: int,
    name: str,
    price: float,
    service_id: Any,
    position: int,
) -> None:
    row = _blank_row(extras.columns)
    row["id"] = new_id
    row["name"] = name
    row["price"] = price
    row["maxQuantity"] = 10
    row["serviceId"] = service_id
    row["position"] = position
    row["aggregatedPrice"] = 0
    extras.append_row(row)


def _process_quote(
    quote_ws: Worksheet,
    services: SqlDump,
    extras: SqlDump,
    sp_id: Any,
    log: Log,
    category_prompt: CategoryPrompt,
) -> None:
    valid_cats = _all_category_ids(services)

    for r in range(2, quote_ws.max_row + 1):
        for c in range(2, quote_ws.max_column + 1):
            val = _cell_numeric_value(quote_ws.cell(row=r, column=c).value)
            if val is None:
                continue
            row_header = _norm_str(quote_ws.cell(row=r, column=1).value)
            col_header = _norm_str(quote_ws.cell(row=1, column=c).value)
            if row_header is None or col_header is None:
                log.write(f"跳过单元格 ({r},{c}): 行表头或列表头为空")
                continue

            is_sp_col = col_header in SP_NAMES

            if not is_sp_col:
                svc_idx = _find_service_indices(
                    services,
                    row_header,
                    category_must_equal=False,
                    match_category=None,
                    sp_id=sp_id,
                )
                if svc_idx:
                    tem = services.rows[svc_idx[0]].get("id")
                    if len(svc_idx) > 1:
                        log.write(
                            f"警告: 行表头={row_header!r} 且 categoryId!=SPId 匹配多行，使用第一行 id={tem}"
                        )
                    er = _find_extra_index(extras, tem, col_header)
                    if er is not None:
                        extras.rows[er]["price"] = val
                        log.write(
                            f"更新 extras 行 {er + 1}: serviceId={tem}, name={col_header!r}, price={val}"
                        )
                    else:
                        mx_pos = _max_position_extras_by_service(extras, tem)
                        nid = _max_id(extras) + 1
                        _append_extra_row(
                            extras,
                            new_id=nid,
                            name=col_header,
                            price=val,
                            service_id=tem,
                            position=mx_pos + 1,
                        )
                        log.write(
                            f"新增 extras: id={nid}, serviceId={tem}, name={col_header!r}, "
                            f"price={val}, position={mx_pos + 1}"
                        )
                else:
                    cat_in = category_prompt(row_header, col_header)
                    tem = _max_id(services) + 1
                    mx_p = _max_position_services_by_category(services, cat_in)
                    _append_service_row(
                        services,
                        new_id=tem,
                        name=row_header,
                        category_id=cat_in,
                        position=mx_p + 1,
                    )
                    log.write(
                        f"新增 services: id={tem}, name={row_header!r}, categoryId={cat_in}, "
                        f"position={mx_p + 1}（用户输入 categoryId）"
                    )
                    mx_pos = _max_position_extras_by_service(extras, tem)
                    nid = _max_id(extras) + 1
                    _append_extra_row(
                        extras,
                        new_id=nid,
                        name=col_header,
                        price=val,
                        service_id=tem,
                        position=mx_pos + 1,
                    )
                    log.write(
                        f"新增 extras: id={nid}, serviceId={tem}, name={col_header!r}, "
                        f"price={val}, position={mx_pos + 1}"
                    )
            else:
                svc_idx = _find_service_indices(
                    services,
                    row_header,
                    category_must_equal=True,
                    match_category=sp_id,
                    sp_id=sp_id,
                )
                if svc_idx:
                    tem = services.rows[svc_idx[0]].get("id")
                    if len(svc_idx) > 1:
                        log.write(
                            f"警告: 行表头={row_header!r} 且 categoryId==SPId 匹配多行，使用第一行 id={tem}"
                        )
                    er = _find_extra_index(extras, tem, col_header)
                    if er is not None:
                        extras.rows[er]["price"] = val
                        log.write(
                            f"更新 extras 行 {er + 1}: serviceId={tem}, name={col_header!r}, price={val}"
                        )
                    else:
                        mx_pos = _max_position_extras_by_service(extras, tem)
                        nid = _max_id(extras) + 1
                        _append_extra_row(
                            extras,
                            new_id=nid,
                            name=col_header,
                            price=val,
                            service_id=tem,
                            position=mx_pos + 1,
                        )
                        log.write(
                            f"新增 extras: id={nid}, serviceId={tem}, name={col_header!r}, "
                            f"price={val}, position={mx_pos + 1}"
                        )
                else:
                    tem = _max_id(services) + 1
                    mx_p = _max_position_services_by_category(services, sp_id)
                    _append_service_row(
                        services,
                        new_id=tem,
                        name=row_header,
                        category_id=sp_id,
                        position=mx_p + 1,
                    )
                    log.write(
                        f"新增 services: id={tem}, name={row_header!r}, categoryId=SPId={sp_id}, "
                        f"position={mx_p + 1}"
                    )
                    mx_pos = _max_position_extras_by_service(extras, tem)
                    nid = _max_id(extras) + 1
                    _append_extra_row(
                        extras,
                        new_id=nid,
                        name=col_header,
                        price=val,
                        service_id=tem,
                        position=mx_pos + 1,
                    )
                    log.write(
                        f"新增 extras: id={nid}, serviceId={tem}, name={col_header!r}, "
                        f"price={val}, position={mx_pos + 1}"
                    )


def run_import(
    quote_path: Path,
    services: SqlDump,
    extras: SqlDump,
    log: Log,
    category_prompt: CategoryPrompt,
) -> None:
    wb = load_workbook(quote_path, data_only=True)
    try:
        quote_ws = wb.active
        sp_id = _find_sp_id(services, extras, log)
        _process_quote(quote_ws, services, extras, sp_id, log, category_prompt)
    finally:
        wb.close()
