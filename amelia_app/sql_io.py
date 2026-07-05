# -*- coding: utf-8 -*-
"""解析与生成 phpMyAdmin 风格的 Amelia SQL 转储文件。"""

from __future__ import annotations

import copy
import re
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, List, Optional, Sequence, Tuple

TABLE_EXTRAS = "adh_amelia_extras"
TABLE_SERVICES = "adh_amelia_services"

EXPECTED_FILES = {
    "adh_amelia_extras.sql": TABLE_EXTRAS,
    "adh_amelia_services.sql": TABLE_SERVICES,
}


@dataclass
class InsertBlock:
    header: str
    row_sqls: List[str]
    row_global_start: int


@dataclass
class SqlDump:
    table_name: str
    columns: List[str]
    column_types: dict[str, str]
    preamble: str
    footer: str
    rows: List[dict[str, Any]]
    insert_blocks: List[InsertBlock] = field(default_factory=list)
    original_rows: List[dict[str, Any]] = field(default_factory=list)
    original_row_sqls: List[str] = field(default_factory=list)

    def get(self, row_idx: int, col: str) -> Any:
        return self.rows[row_idx].get(col)

    def set(self, row_idx: int, col: str, val: Any) -> None:
        self.rows[row_idx][col] = val

    def find_rows(self, **criteria: Any) -> List[int]:
        out: List[int] = []
        for i, row in enumerate(self.rows):
            ok = True
            for k, v in criteria.items():
                if not _same_key(row.get(k), v):
                    ok = False
                    break
            if ok:
                out.append(i)
        return out

    def row_changed(self, idx: int) -> bool:
        if idx >= len(self.original_rows):
            return True
        return not _rows_equal(self.rows[idx], self.original_rows[idx])

    def append_row(self, row: dict[str, Any]) -> None:
        self.rows.append(row)
        blank_sql = _build_row_sql(row, self.columns, self.column_types, None)
        self.original_row_sqls.append(blank_sql)
        self.original_rows.append(copy.deepcopy(row))
        if self.insert_blocks:
            self.insert_blocks[-1].row_sqls.append(blank_sql)
        else:
            self.insert_blocks.append(
                InsertBlock(
                    header=_default_insert_header(self.table_name, self.columns),
                    row_sqls=[blank_sql],
                    row_global_start=0,
                )
            )


def _rows_equal(a: dict[str, Any], b: dict[str, Any]) -> bool:
    if set(a.keys()) != set(b.keys()):
        return False
    for k in a:
        if not _values_equal(a.get(k), b.get(k)):
            return False
    return True


def _values_equal(a: Any, b: Any) -> bool:
    if a is None and b is None:
        return True
    if a is None or b is None:
        return False
    if isinstance(a, (int, float)) and isinstance(b, (int, float)):
        return float(a) == float(b)
    return str(a) == str(b)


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


def validate_uploaded_pair(paths: Sequence[Path]) -> Tuple[Path, Path]:
    if len(paths) != 2:
        raise ValueError("请上传恰好两个 SQL 文件：adh_amelia_extras.sql 与 adh_amelia_services.sql")
    by_name = {p.name: p for p in paths}
    missing = [n for n in EXPECTED_FILES if n not in by_name]
    if missing:
        raise ValueError(f"文件名不正确，需要: {', '.join(EXPECTED_FILES)}，收到: {[p.name for p in paths]}")
    extras_p = by_name["adh_amelia_extras.sql"]
    services_p = by_name["adh_amelia_services.sql"]
    ex_text = extras_p.read_text(encoding="utf-8", errors="replace")
    sv_text = services_p.read_text(encoding="utf-8", errors="replace")
    if TABLE_EXTRAS not in ex_text or f"INSERT INTO `{TABLE_EXTRAS}`" not in ex_text:
        raise ValueError(f"{extras_p.name} 不是有效的 adh_amelia_extras SQL 转储")
    if TABLE_SERVICES not in sv_text or f"INSERT INTO `{TABLE_SERVICES}`" not in sv_text:
        raise ValueError(f"{services_p.name} 不是有效的 adh_amelia_services SQL 转储")
    return extras_p, services_p


def load_sql_dump(path: Path, expected_table: str) -> SqlDump:
    text = path.read_text(encoding="utf-8", errors="replace")
    return parse_sql_dump(text, expected_table)


def parse_sql_dump(text: str, expected_table: str) -> SqlDump:
    cols, types = _parse_create_table(text, expected_table)
    if not cols:
        raise ValueError(f"无法在 SQL 中找到表 {expected_table} 的 CREATE TABLE 定义")

    insert_pattern = re.compile(
        rf"INSERT\s+INTO\s+`{expected_table}`\s*\(([^)]+)\)\s*VALUES\s*",
        re.IGNORECASE,
    )
    matches = list(insert_pattern.finditer(text))
    if not matches:
        raise ValueError(f"SQL 中缺少 INSERT INTO `{expected_table}` 语句")

    col_list = [_strip_backticks(c.strip()) for c in matches[0].group(1).split(",")]
    if col_list:
        cols = col_list

    preamble = text[: matches[0].start()]
    last_block_end = _find_block_end(text, matches[-1].end())
    footer = text[last_block_end:]

    rows: List[dict[str, Any]] = []
    row_sqls: List[str] = []
    blocks: List[InsertBlock] = []

    for m in matches:
        header = text[m.start() : m.end()]
        block_end = _find_block_end(text, m.end())
        values_part = text[m.end() : block_end].rstrip()
        if values_part.endswith(";"):
            values_part = values_part[:-1]

        tuples, sql_chunks = _parse_value_tuples(values_part, len(cols))
        block = InsertBlock(header=header, row_sqls=[], row_global_start=len(rows))
        for tup, chunk in zip(tuples, sql_chunks):
            if len(tup) != len(cols):
                raise ValueError(f"列数不匹配: 期望 {len(cols)}，得到 {len(tup)}")
            rows.append(dict(zip(cols, tup)))
            row_sqls.append(chunk)
            block.row_sqls.append(chunk)
        blocks.append(block)

    dump = SqlDump(
        table_name=expected_table,
        columns=cols,
        column_types=types,
        preamble=preamble,
        footer=footer,
        rows=rows,
        insert_blocks=blocks,
        original_rows=copy.deepcopy(rows),
        original_row_sqls=list(row_sqls),
    )
    return dump


def write_sql_dump(dump: SqlDump, path: Path) -> None:
    path.write_text(dump_to_text(dump), encoding="utf-8")


def dump_to_text(dump: SqlDump) -> str:
    parts: List[str] = []
    parts.append(dump.preamble.rstrip("\n"))
    if dump.preamble and not dump.preamble.endswith("\n"):
        parts.append("")

    global_idx = 0
    for bi, block in enumerate(dump.insert_blocks):
        parts.append(block.header.rstrip("\n"))
        lines: List[str] = []
        for local_i, _ in enumerate(block.row_sqls):
            idx = global_idx + local_i
            if idx < len(dump.rows) and not dump.row_changed(idx):
                row_text = dump.original_row_sqls[idx]
            elif idx < len(dump.rows):
                row_text = _build_row_sql(
                    dump.rows[idx],
                    dump.columns,
                    dump.column_types,
                    dump.original_row_sqls[idx] if idx < len(dump.original_row_sqls) else None,
                )
            else:
                row_text = block.row_sqls[local_i]
            lines.append(row_text)

        for i, line in enumerate(lines):
            if i == 0:
                parts.append(line)
            else:
                if line.startswith("("):
                    parts.append("," + line)
                else:
                    parts.append(line)
        if lines:
            parts[-1] = parts[-1].rstrip(",") + ";"
        global_idx += len(block.row_sqls)

    footer = dump.footer
    if footer.startswith("\n"):
        footer = footer[1:]
    parts.append(footer)
    return "\n".join(parts)


def _default_insert_header(table: str, columns: List[str]) -> str:
    col_list = ", ".join(f"`{c}`" for c in columns)
    return f"INSERT INTO `{table}` ({col_list}) VALUES\n"


def _find_block_end(text: str, values_start: int) -> int:
    in_str = False
    escape = False
    quote = ""
    depth = 0
    i = values_start
    n = len(text)
    while i < n:
        ch = text[i]
        if in_str:
            if escape:
                escape = False
            elif ch == "\\":
                escape = True
            elif ch == quote:
                in_str = False
        elif ch in ("'", '"'):
            in_str = True
            quote = ch
        elif ch == "(":
            depth += 1
        elif ch == ")":
            depth -= 1
        elif ch == ";" and depth == 0:
            return i + 1
        i += 1
    markers = (
        r";\s*\n\s*--\s*\n\s*--\s*转储表的索引",
        r";\s*\n\s*INSERT\s+INTO",
    )
    sub = text[values_start:]
    for pat in markers:
        m = re.search(pat, sub, re.IGNORECASE)
        if m and m.start() == 0:
            return values_start + 1
    semi = text.rfind(";")
    return semi + 1 if semi >= 0 else n


def _parse_create_table(text: str, table: str) -> Tuple[List[str], dict[str, str]]:
    m = re.search(
        rf"CREATE\s+TABLE\s+`{table}`\s*\((.*?)\)\s*ENGINE",
        text,
        re.IGNORECASE | re.DOTALL,
    )
    if not m:
        return [], {}
    body = m.group(1)
    cols: List[str] = []
    types: dict[str, str] = {}
    for line in body.split("\n"):
        line = line.strip().rstrip(",")
        if not line.startswith("`"):
            continue
        cm = re.match(r"`(\w+)`\s+(\S+)", line)
        if cm:
            cols.append(cm.group(1))
            types[cm.group(1)] = cm.group(2).lower()
    return cols, types


def _parse_value_tuples(
    values_text: str, ncol: int
) -> Tuple[List[Tuple[Any, ...]], List[str]]:
    tuples: List[Tuple[Any, ...]] = []
    chunks: List[str] = []
    i = 0
    n = len(values_text)
    while i < n:
        while i < n and values_text[i] in " \t\n\r,":
            i += 1
        if i >= n or values_text[i] != "(":
            break
        depth = 0
        start = i
        in_str = False
        escape = False
        quote = ""
        while i < n:
            ch = values_text[i]
            if in_str:
                if escape:
                    escape = False
                elif ch == "\\":
                    escape = True
                elif ch == quote:
                    in_str = False
            else:
                if ch in ("'", '"'):
                    in_str = True
                    quote = ch
                elif ch == "(":
                    depth += 1
                elif ch == ")":
                    depth -= 1
                    if depth == 0:
                        chunk = values_text[start : i + 1]
                        inner = chunk[1:-1]
                        fields = _split_fields(inner)
                        parsed = tuple(_parse_sql_literal(f.strip()) for f in fields)
                        tuples.append(parsed)
                        chunks.append(chunk)
                        i += 1
                        break
            i += 1
        else:
            break
    return tuples, chunks


def _split_fields(s: str) -> List[str]:
    fields: List[str] = []
    cur: List[str] = []
    in_str = False
    escape = False
    quote = ""
    for ch in s:
        if in_str:
            cur.append(ch)
            if escape:
                escape = False
            elif ch == "\\":
                escape = True
            elif ch == quote:
                in_str = False
        elif ch in ("'", '"'):
            in_str = True
            quote = ch
            cur.append(ch)
        elif ch == ",":
            fields.append("".join(cur))
            cur = []
        else:
            cur.append(ch)
    if cur:
        fields.append("".join(cur))
    return fields


def _parse_sql_literal(token: str) -> Any:
    if token.upper() == "NULL":
        return None
    if len(token) >= 2 and token[0] == token[-1] and token[0] in ("'", '"'):
        inner = token[1:-1]
        inner = inner.replace("\\'", "'").replace('\\"', '"').replace("\\\\", "\\")
        return inner
    try:
        if "." in token:
            return float(token)
        return int(token)
    except ValueError:
        return token


def _build_row_sql(
    row: dict[str, Any],
    columns: List[str],
    column_types: dict[str, str],
    original_row_sql: Optional[str],
) -> str:
    if original_row_sql and _row_matches_sql(row, columns, original_row_sql):
        return original_row_sql

    if original_row_sql:
        orig_fields = _split_fields(original_row_sql[1:-1])
        if len(orig_fields) == len(columns):
            new_fields = list(orig_fields)
            orig_row = {
                c: _parse_sql_literal(orig_fields[i].strip())
                for i, c in enumerate(columns)
            }
            for i, col in enumerate(columns):
                if not _values_equal(row.get(col), orig_row.get(col)):
                    new_fields[i] = _format_sql_value(
                        row.get(col), column_types.get(col, ""), original_token=orig_fields[i]
                    )
            return "(" + ", ".join(new_fields) + ")"

    vals = [_format_sql_value(row.get(c), column_types.get(c, "")) for c in columns]
    return "(" + ", ".join(vals) + ")"


def _row_matches_sql(row: dict[str, Any], columns: List[str], row_sql: str) -> bool:
    fields = _split_fields(row_sql[1:-1])
    if len(fields) != len(columns):
        return False
    for i, col in enumerate(columns):
        if not _values_equal(row.get(col), _parse_sql_literal(fields[i].strip())):
            return False
    return True


def _format_sql_value(val: Any, col_type: str, *, original_token: Optional[str] = None) -> str:
    if val is None:
        return "NULL"
    if isinstance(val, bool):
        return "1" if val else "0"
    if isinstance(val, (int, float)) and not isinstance(val, bool):
        if "int" in col_type and "double" not in col_type and "decimal" not in col_type:
            iv = int(val) if float(val) == int(float(val)) else val
            return str(iv)
        if float(val) == int(float(val)):
            return str(int(val))
        return str(val)
    s = str(val)
    use_json_escape = (
        original_token is not None and '\\"' in original_token
    ) or (s.startswith("{") and s.endswith("}"))
    if use_json_escape:
        s = s.replace("\\", "\\\\").replace('"', '\\"')
    else:
        s = s.replace("\\", "\\\\")
    s = s.replace("'", "\\'")
    return f"'{s}'"


def _strip_backticks(name: str) -> str:
    return name.strip().strip("`").strip()
