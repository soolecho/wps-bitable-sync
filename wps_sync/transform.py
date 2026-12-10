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


def process_value(
    value: Any,
    chars: str = "",
    trim_start: int = 0,
    trim_end: int = 0,
    prefix: str = "",
    suffix: str = "",
) -> Any:
    """对写入目标表的值做字符处理；非文本值仅在需要加前后缀时转成文本。"""
    if isinstance(value, str):
        text = value
        if chars:
            text = text.translate({ord(char): None for char in chars})
        if trim_start:
            text = text[trim_start:]
        if trim_end:
            text = text[:-trim_end] if trim_end < len(text) else ""
        if text:
            text = f"{prefix}{text}{suffix}"
        return text
    if isinstance(value, (int, float, bool)) and (prefix or suffix):
        return f"{prefix}{value}{suffix}"
    return value


def matches_filter(value: Any, rule: dict) -> bool:
    """判断一个字段值是否满足单条筛选规则。"""
    text = "" if value is None else str(value)
    expected = str(rule.get("value") or "")
    operator = str(rule.get("operator") or "contains")
    haystack = text.casefold()
    needle = expected.casefold()

    if operator == "equals":
        return haystack.strip() == needle.strip()
    if operator == "not_equals":
        return haystack.strip() != needle.strip()
    if operator == "contains":
        return needle in haystack
    if operator == "not_contains":
        return needle not in haystack
    if operator == "starts_with":
        return haystack.startswith(needle)
    if operator == "ends_with":
        return haystack.endswith(needle)
    if operator == "is_empty":
        return not text.strip()
    if operator == "not_empty":
        return bool(text.strip())
    return True


def filter_records(records: list, rules: list[dict], match: str = "all") -> list:
    """按字段条件筛选记录；match=all 为全部满足，any 为任一满足。"""
    active = [
        rule
        for rule in (rules or [])
        if isinstance(rule, dict) and str(rule.get("field") or "").strip()
    ]
    if not active:
        return records

    result = []
    for record in records:
        fields = _field_dict(record)
        checks = [
            matches_filter(flatten(fields.get(str(rule["field"]).strip())), rule)
            for rule in active
        ]
        if (any(checks) if match == "any" else all(checks)):
            result.append(record)
    return result


def records_to_matrix(
    records: list,
    columns: list[tuple[str, str]] | None = None,
    field_order: list[str] | None = None,
    include_header: bool = True,
    sanitize_rules: list[dict] | None = None,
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
    rules = [rule for rule in (sanitize_rules or []) if isinstance(rule, dict)]
    for record in records:
        fields = _field_dict(record)
        row: list[Any] = []
        for src, _ in selected:
            value = flatten(fields.get(src))
            for rule in rules:
                if rule.get("source") and rule["source"] != src:
                    continue
                value = process_value(
                    value,
                    chars=str(rule.get("chars") or ""),
                    trim_start=int(rule.get("trim_start") or 0),
                    trim_end=int(rule.get("trim_end") or 0),
                    prefix=str(rule.get("prefix") or ""),
                    suffix=str(rule.get("suffix") or ""),
                )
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
