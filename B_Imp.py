# -*- coding: utf-8 -*-
"""
根据「报价全表」同步更新 Amelia 的 services / extras 工作簿。
运行前请将报价表、adh_amelia_services.xlsx、adh_amelia_extras.xlsx 置于本脚本同目录。
输出：adh_amelia_extras_out.xlsx、adh_amelia_services_out.xlsx、B_Imp_modification_log.txt

依赖：pip install openpyxl
"""

from __future__ import annotations

import re
import shutil
from pathlib import Path
from typing import Any, Dict, List, Optional

from openpyxl import load_workbook
from openpyxl.worksheet.worksheet import Worksheet

# ---------------------------------------------------------------------------
# 可配置常量
# ---------------------------------------------------------------------------
QUOTE_FILENAME = "报价全表4.26上线.xlsx"
SERVICES_SRC = "adh_amelia_services.xlsx"
EXTRAS_SRC = "adh_amelia_extras.xlsx"
SERVICES_OUT = "adh_amelia_services_out.xlsx"
EXTRAS_OUT = "adh_amelia_extras_out.xlsx"
LOG_OUT = "B_Imp_modification_log.txt"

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
    def __init__(self, path: Path) -> None:
        self.path = path
        self.lines: List[str] = []

    def write(self, msg: str) -> None:
        self.lines.append(msg)

    def flush(self) -> None:
        self.path.write_text("\n".join(self.lines) + "\n", encoding="utf-8")


def _norm_str(v: Any) -> Optional[str]:
    if v is None:
        return None
    if isinstance(v, str):
        s = v.strip()
        return s if s else None
    return str(v).strip() or None


def _cell_numeric_value(v: Any) -> Optional[float]:
    """若单元格为可解析的数值且非 0，返回 float；否则返回 None（视为跳过）。"""
    if v is None:
        return None
    if isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        if isinstance(v, float) and (v != v):  # NaN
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


def _header_map(ws: Worksheet, row: int = 1) -> Dict[str, int]:
    m: Dict[str, int] = {}
    for cell in ws[row]:
        key = _norm_str(cell.value)
        if key is not None and key not in m:
            m[key] = cell.column
    return m


def _find_sp_id(services_ws: Worksheet, extras_ws: Worksheet, log: Log) -> Any:
    eh = _header_map(extras_ws)
    if "name" not in eh or "serviceId" not in eh:
        raise RuntimeError("adh_amelia_extras.xlsx 缺少必要列：name 或 serviceId")
    nc, sc = eh["name"], eh["serviceId"]
    for r in range(2, extras_ws.max_row + 1):
        if _norm_str(extras_ws.cell(row=r, column=nc).value) == "Screen Protector":
            sid = extras_ws.cell(row=r, column=sc).value
            log.write(f"选用 extras 第 {r} 行 name=Screen Protector，serviceId={sid}")
            break
    else:
        raise RuntimeError("adh_amelia_extras.xlsx 中未找到 name 为 Screen Protector 的行")

    sh = _header_map(services_ws)
    if "id" not in sh or "categoryId" not in sh:
        raise RuntimeError("adh_amelia_services.xlsx 缺少必要列：id 或 categoryId")
    ic, cc = sh["id"], sh["categoryId"]
    for r in range(2, services_ws.max_row + 1):
        if services_ws.cell(row=r, column=ic).value == sid:
            spid = services_ws.cell(row=r, column=cc).value
            log.write(f"对应 services 第 {r} 行 id={sid}，categoryId(SPId)={spid}")
            return spid
    raise RuntimeError(f"adh_amelia_services.xlsx 中不存在 id 与 serviceId={sid} 一致的行")


def _all_category_ids(services_ws: Worksheet) -> set:
    sh = _header_map(services_ws)
    cc = sh["categoryId"]
    out = set()
    for r in range(2, services_ws.max_row + 1):
        v = services_ws.cell(row=r, column=cc).value
        if v is not None and v != "":
            out.add(v)
    return out


def _max_id(ws: Worksheet, id_col: int) -> int:
    mx = 0
    for r in range(2, ws.max_row + 1):
        v = ws.cell(row=r, column=id_col).value
        if isinstance(v, (int, float)) and not isinstance(v, bool):
            if int(v) == v:
                mx = max(mx, int(v))
    return mx


def _max_position_services_by_category(
    services_ws: Worksheet, pos_col: int, cat_col: int, category_id: Any
) -> int:
    mx = 0
    for r in range(2, services_ws.max_row + 1):
        if services_ws.cell(row=r, column=cat_col).value == category_id:
            pv = services_ws.cell(row=r, column=pos_col).value
            if isinstance(pv, (int, float)) and not isinstance(pv, bool):
                if int(pv) == pv:
                    mx = max(mx, int(pv))
    return mx


def _max_position_extras_by_service(
    extras_ws: Worksheet, pos_col: int, sid_col: int, service_id: Any
) -> int:
    mx = 0
    for r in range(2, extras_ws.max_row + 1):
        if extras_ws.cell(row=r, column=sid_col).value == service_id:
            pv = extras_ws.cell(row=r, column=pos_col).value
            if isinstance(pv, (int, float)) and not isinstance(pv, bool):
                if int(pv) == pv:
                    mx = max(mx, int(pv))
    return mx


def _find_service_rows(
    services_ws: Worksheet,
    name_col: int,
    cat_col: int,
    row_name: str,
    *,
    category_must_equal: bool,
    match_category: Any,
    sp_id: Any,
) -> List[int]:
    """返回匹配行号列表（数据行）。match_category 在 category_must_equal 为 True 时用于相等比较。"""
    rows: List[int] = []
    for r in range(2, services_ws.max_row + 1):
        if _norm_str(services_ws.cell(row=r, column=name_col).value) != row_name:
            continue
        cid = services_ws.cell(row=r, column=cat_col).value
        if category_must_equal:
            if cid == match_category:
                rows.append(r)
        else:
            if cid != sp_id:
                rows.append(r)
    return rows


def _find_extra_row(
    extras_ws: Worksheet,
    sid_col: int,
    name_col: int,
    service_id: Any,
    extra_name: str,
) -> Optional[int]:
    for r in range(2, extras_ws.max_row + 1):
        if extras_ws.cell(row=r, column=sid_col).value != service_id:
            continue
        if _norm_str(extras_ws.cell(row=r, column=name_col).value) == extra_name:
            return r
    return None


def _prompt_category_id(row_name: str, col_name: str, valid: set) -> Any:
    q = f"请确定【{row_name}】的【{col_name}】服务归属的categoryId\n请输入纯数值: "
    raw = input(q).strip()
    if not raw or not re.fullmatch(r"-?\d+", raw):
        raise ValueError(f"categoryId 必须为纯数值，收到: {raw!r}")
    val_int = int(raw)
    for x in valid:
        try:
            if int(float(x)) == val_int:
                return x
        except (TypeError, ValueError):
            continue
    raise ValueError(
        f"categoryId={val_int} 在 adh_amelia_services.xlsx 的 categoryId 列中不存在"
    )


def _append_service_row(
    services_ws: Worksheet,
    sh: Dict[str, int],
    *,
    new_id: int,
    name: str,
    category_id: Any,
    position: int,
) -> None:
    """在表尾追加一行，按表头名写入指定列，其余列留空。"""
    new_r = services_ws.max_row + 1
    # 先整行清空（openpyxl 新行默认可不写）
    for c in range(1, services_ws.max_column + 1):
        services_ws.cell(row=new_r, column=c, value=None)

    def setv(col_name: str, val: Any) -> None:
        if col_name in sh:
            services_ws.cell(row=new_r, column=sh[col_name], value=val)

    setv("id", new_id)
    setv("name", name)
    setv("color", NEW_SERVICE_COLOR)
    setv("price", 0)
    setv("status", "visible")
    setv("categoryId", category_id)
    setv("minCapacity", 1)
    setv("maxCapacity", 10)
    setv("duration", 3600)
    setv("bringingAnyone", 1)
    setv("priority", "least_expensive")
    setv("position", position)
    setv("show", 1)
    setv("aggregatedPrice", 1)
    setv("settings", NEW_SERVICE_SETTINGS)
    setv("recurringCycle", "disabled")
    setv("recurringSub", "future")
    setv("recurringPayment", 0)
    setv("depositPayment", "disabled")
    setv("depositPerPerson", 1)
    setv("deposit", 0)
    setv("fullPayment", 0)
    setv("mandatoryExtra", 0)
    setv("customPricing", NEW_SERVICE_CUSTOM_PRICING)


def _append_extra_row(
    extras_ws: Worksheet,
    eh: Dict[str, int],
    *,
    new_id: int,
    name: str,
    price: float,
    service_id: Any,
    position: int,
) -> None:
    new_r = extras_ws.max_row + 1
    for c in range(1, extras_ws.max_column + 1):
        extras_ws.cell(row=new_r, column=c, value=None)

    def setv(col_name: str, val: Any) -> None:
        if col_name in eh:
            extras_ws.cell(row=new_r, column=eh[col_name], value=val)

    setv("id", new_id)
    setv("name", name)
    setv("price", price)
    setv("maxQuantity", 10)
    setv("serviceId", service_id)
    setv("position", position)
    setv("aggregatedPrice", 0)


def _process_quote(
    quote_ws: Worksheet,
    services_ws: Worksheet,
    extras_ws: Worksheet,
    sp_id: Any,
    log: Log,
) -> None:
    sh = _header_map(services_ws)
    eh = _header_map(extras_ws)
    need_s = ("id", "name", "categoryId", "position")
    need_e = ("id", "name", "serviceId", "position", "price", "maxQuantity", "aggregatedPrice")
    for k in need_s:
        if k not in sh:
            raise RuntimeError(f"services 表缺少列: {k}")
    for k in need_e:
        if k not in eh:
            raise RuntimeError(f"extras 表缺少列: {k}")

    sid_c, sname_c, scat_c, spos_c = sh["id"], sh["name"], sh["categoryId"], sh["position"]
    eid_c, ename_c, esid_c, epos_c, eprice_c = (
        eh["id"],
        eh["name"],
        eh["serviceId"],
        eh["position"],
        eh["price"],
    )
    valid_cats_snapshot = _all_category_ids(services_ws)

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
                svc_rows = _find_service_rows(
                    services_ws,
                    sname_c,
                    scat_c,
                    row_header,
                    category_must_equal=False,
                    match_category=None,
                    sp_id=sp_id,
                )
                if svc_rows:
                    tem = services_ws.cell(row=svc_rows[0], column=sid_c).value
                    if len(svc_rows) > 1:
                        log.write(
                            f"警告: 行表头={row_header!r} 且 categoryId!=SPId 匹配多行，使用第一行 id={tem}"
                        )
                    er = _find_extra_row(extras_ws, esid_c, ename_c, tem, col_header)
                    if er is not None:
                        extras_ws.cell(row=er, column=eprice_c, value=val)
                        log.write(
                            f"更新 extras 行 {er}: serviceId={tem}, name={col_header!r}, price={val}"
                        )
                    else:
                        mx_pos = _max_position_extras_by_service(extras_ws, epos_c, esid_c, tem)
                        mx_id = _max_id(extras_ws, eid_c)
                        nid = mx_id + 1
                        _append_extra_row(
                            extras_ws,
                            eh,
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
                    cat_in = _prompt_category_id(
                        row_header, col_header, valid_cats_snapshot
                    )
                    mx_sid = _max_id(services_ws, sid_c)
                    tem = mx_sid + 1
                    mx_p = _max_position_services_by_category(services_ws, spos_c, scat_c, cat_in)
                    _append_service_row(
                        services_ws,
                        sh,
                        new_id=tem,
                        name=row_header,
                        category_id=cat_in,
                        position=mx_p + 1,
                    )
                    log.write(
                        f"新增 services: id={tem}, name={row_header!r}, categoryId={cat_in}, "
                        f"position={mx_p + 1}（用户输入 categoryId）"
                    )
                    mx_pos = _max_position_extras_by_service(extras_ws, epos_c, esid_c, tem)
                    mx_id = _max_id(extras_ws, eid_c)
                    nid = mx_id + 1
                    _append_extra_row(
                        extras_ws,
                        eh,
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
                svc_rows = _find_service_rows(
                    services_ws,
                    sname_c,
                    scat_c,
                    row_header,
                    category_must_equal=True,
                    match_category=sp_id,
                    sp_id=sp_id,
                )
                if svc_rows:
                    tem = services_ws.cell(row=svc_rows[0], column=sid_c).value
                    if len(svc_rows) > 1:
                        log.write(
                            f"警告: 行表头={row_header!r} 且 categoryId==SPId 匹配多行，使用第一行 id={tem}"
                        )
                    er = _find_extra_row(extras_ws, esid_c, ename_c, tem, col_header)
                    if er is not None:
                        extras_ws.cell(row=er, column=eprice_c, value=val)
                        log.write(
                            f"更新 extras 行 {er}: serviceId={tem}, name={col_header!r}, price={val}"
                        )
                    else:
                        mx_pos = _max_position_extras_by_service(extras_ws, epos_c, esid_c, tem)
                        mx_id = _max_id(extras_ws, eid_c)
                        nid = mx_id + 1
                        _append_extra_row(
                            extras_ws,
                            eh,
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
                    mx_sid = _max_id(services_ws, sid_c)
                    tem = mx_sid + 1
                    mx_p = _max_position_services_by_category(services_ws, spos_c, scat_c, sp_id)
                    _append_service_row(
                        services_ws,
                        sh,
                        new_id=tem,
                        name=row_header,
                        category_id=sp_id,
                        position=mx_p + 1,
                    )
                    log.write(
                        f"新增 services: id={tem}, name={row_header!r}, categoryId=SPId={sp_id}, "
                        f"position={mx_p + 1}"
                    )
                    mx_pos = _max_position_extras_by_service(extras_ws, epos_c, esid_c, tem)
                    mx_id = _max_id(extras_ws, eid_c)
                    nid = mx_id + 1
                    _append_extra_row(
                        extras_ws,
                        eh,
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


def main() -> None:
    base = Path(__file__).resolve().parent
    quote_path = base / QUOTE_FILENAME
    src_srv = base / SERVICES_SRC
    src_ext = base / EXTRAS_SRC
    out_srv = base / SERVICES_OUT
    out_ext = base / EXTRAS_OUT
    log_path = base / LOG_OUT

    for p in (quote_path, src_srv, src_ext):
        if not p.is_file():
            raise FileNotFoundError(f"缺少文件: {p}")

    shutil.copy2(src_srv, out_srv)
    shutil.copy2(src_ext, out_ext)

    log = Log(log_path)
    log.write(f"工作目录: {base}")
    log.write(f"报价表: {quote_path.name}")
    log.write(f"输出 services: {out_srv.name}")
    log.write(f"输出 extras: {out_ext.name}")

    wb_quote = load_workbook(quote_path, data_only=True)
    quote_ws = wb_quote.active

    wb_srv = load_workbook(out_srv)
    wb_ext = load_workbook(out_ext)
    services_ws = wb_srv.active
    extras_ws = wb_ext.active

    sp_id = _find_sp_id(services_ws, extras_ws, log)

    _process_quote(quote_ws, services_ws, extras_ws, sp_id, log)

    wb_srv.save(out_srv)
    wb_ext.save(out_ext)
    log.write("已保存 services / extras 输出文件。")
    log.flush()
    print(f"完成。日志: {log_path}")


if __name__ == "__main__":
    main()
