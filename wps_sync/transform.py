"""多维表格记录 -> 二维数组（可直接写入表格）。"""

from __future__ import annotations

import json
import re
from typing import Any

_CELL_RE = re.compile(r"^([A-Za-z]+)(\d+)$")


def parse_columns(raw: str) -> list[tuple[str, str]]:
    """解析 COLUMNS 配置：'订单号,客户=客户名称' -> [('订单号','订单号'), ...]"""
    pairs: list[tuple[str, str]] = []
    for part in (raw or "").split(","):
        part = part.strip()
        if not part:
            continue
        if "=" in part:
            src, dst = part.split("=", 1)
        else:
            src = dst = part
        if src.strip():
            pairs.append((src.strip(), dst.strip()))
    return pairs


def flatten(value: Any) -> Any:
    """把多维表格的复杂字段值压成表格能接受的标量。"""
    if value is None:
        return ""
    if isinstance(value, (str, int, float, bool)):
        return value
    if isinstance(value, list):
        parts = [str(flatten(item)).strip() for item in value]
        return "、".join(part for part in parts if part)
    if isinstance(value, dict):
        for key in ("text", "name", "displayName", "value", "url"):
            if key in value and isinstance(value[key], (str, int, float)):
                return flatten(value[key])
        return json.dumps(value, ensure_ascii=False)
    return str(value)


def _field_dict(record: Any) -> dict:
    if isinstance(record, dict):
        fields = record.get("fields")
        if isinstance(fields, dict):
            return fields
        return record
    return {}


def strip_chars(value: Any, chars: str) -> Any:
    """删除字符串中的指定字符；非字符串原样返回。"""
    if not chars or not isinstance(value, str):
        return value
    return value.translate({ord(char): None for char in chars})


def records_to_matrix(
    records: list,
    columns: list[tuple[str, str]] | None = None,
    field_order: list[str] | None = None,
    include_header: bool = True,
    sanitize_columns: set[str] | None = None,
    sanitize_chars: str = "",
) -> tuple[list[list[Any]], list[str]]:
    """返回 (二维数组, 配置中存在但源表缺失的字段)。"""
    if not isinstance(records, list):
        raise ValueError("records 必须是数组")

    # 字段顺序：源表字段元信息优先，其次按记录出现顺序
    discovered: list[str] = []
    if field_order:
        discovered.extend([name for name in field_order if name])
    for record in records:
        for key in _field_dict(record).keys():
            if key not in discovered:
                discovered.append(key)

    if columns:
        selected = [(src, dst) for src, dst in columns if src in discovered]
        missing = [src for src, _ in columns if src not in discovered]
        if not selected:
            raise ValueError(
                "COLUMNS 里配置的字段在源表中都不存在，现有字段：" + "、".join(discovered)
            )
    else:
        selected = [(name, name) for name in discovered]
        missing = []

    matrix: list[list[Any]] = []
    if include_header:
        matrix.append([dst for _, dst in selected])
    sanitize_columns = sanitize_columns or set()
    for record in records:
        fields = _field_dict(record)
        row: list[Any] = []
        for src, _ in selected:
            value = flatten(fields.get(src))
            if sanitize_chars and (not sanitize_columns or src in sanitize_columns):
                value = strip_chars(value, sanitize_chars)
            row.append(value)
        matrix.append(row)

    return matrix, missing


def cell_position(cell: str) -> tuple[str, int]:
    """把 A1 拆成 (列字母, 行号)。"""
    match = _CELL_RE.match((cell or "A1").strip())
    if not match:
        raise ValueError(f"起始单元格格式不对：{cell}")
    return match.group(1).upper(), int(match.group(2))


def offset_cell(cell: str, row_offset: int) -> str:
    """A1 向下偏移若干行。"""
    letters, row = cell_position(cell)
    return f"{letters}{row + row_offset}"
