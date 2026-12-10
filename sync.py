#!/usr/bin/env python3
"""金山多维表格 -> WPS/金山文档在线表格 同步脚本。

流程：调用源多维表格的 AirScript 取记录 -> 转成二维数组
      -> 调用目标在线表格的 AirScript 写入单元格。
两边都只需要脚本 webhook 链接 + AirScript 令牌。
"""

from __future__ import annotations

import argparse
import json
import logging
import os
import re
import sys
import time
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

try:
    from dotenv import load_dotenv
except ImportError:  # 图形界面直接传配置，没装 python-dotenv 也能运行
    def load_dotenv(*args: Any, **kwargs: Any) -> bool:
        return False

from wps_sync import airscript, transform

BASE_DIR = Path(__file__).resolve().parent
load_dotenv(BASE_DIR / ".env")


@dataclass
class Config:
    source_webhook: str
    source_token: str
    source_sheet_id: Any
    source_view_id: str
    source_page_size: int
    target_webhook: str
    target_token: str
    target_sheet_name: str
    target_start_cell: str
    target_clear: bool
    target_chunk_rows: int
    columns_raw: str
    include_header: bool
    target_columns_raw: str = ""
    target_fill_columns_raw: str = ""
    sanitize_enabled: bool = False
    sanitize_rules: list[dict] = field(default_factory=list)
    filter_rules: list[dict] = field(default_factory=list)
    filter_match: str = "all"


def _env(name: str, default: str = "") -> str:
    return (os.environ.get(name) or default).strip()


def _env_int(name: str, default: int = 0) -> int:
    try:
        return int(_env(name, str(default)) or default)
    except ValueError:
        return default


def _env_sanitize_rules() -> list[dict]:
    chars = _env("SANITIZE_CHARS")
    trim_start = _env_int("SANITIZE_TRIM_START")
    trim_end = _env_int("SANITIZE_TRIM_END")
    prefix = _env("SANITIZE_PREFIX")
    suffix = _env("SANITIZE_SUFFIX")
    if not any((chars, trim_start, trim_end, prefix, suffix)):
        return []
    columns = [
        part.strip()
        for part in _env("SANITIZE_COLUMNS").split(",")
        if part.strip()
    ] or [""]
    return [
        {
            "source": source,
            "chars": chars,
            "trim_start": trim_start,
            "trim_end": trim_end,
            "prefix": prefix,
            "suffix": suffix,
        }
        for source in columns
    ]


def _require(value: str, name: str) -> str:
    if not value:
        raise SystemExit(f"缺少配置 {name}，请在 .env 中填写")
    return value


def load_config() -> Config:
    sheet_id = _env("SOURCE_SHEET_ID")
    if sheet_id.isdigit():
        sheet_id = int(sheet_id)

    return Config(
        source_webhook=_env("SOURCE_WEBHOOK"),
        source_token=_env("SOURCE_TOKEN"),
        source_sheet_id=sheet_id,
        source_view_id=_env("SOURCE_VIEW_ID"),
        source_page_size=int(_env("SOURCE_PAGE_SIZE", "200") or 200),
        target_webhook=_env("TARGET_WEBHOOK"),
        target_token=_env("TARGET_TOKEN"),
        target_sheet_name=_env("TARGET_SHEET_NAME"),
        target_start_cell=_env("TARGET_START_CELL", "A1") or "A1",
        target_clear=_env("TARGET_CLEAR", "1") not in ("0", "false", "False"),
        target_chunk_rows=int(_env("TARGET_CHUNK_ROWS", "50") or 50),
        columns_raw=_env("COLUMNS"),
        include_header=_env("INCLUDE_HEADER", "1") not in ("0", "false", "False"),
        target_columns_raw=_env("TARGET_COLUMNS"),
        target_fill_columns_raw=_env("TARGET_FILL_COLUMNS"),
        sanitize_enabled=_env("SANITIZE_ENABLED", "0") not in ("0", "false", "False"),
        sanitize_rules=_env_sanitize_rules(),
    )


def list_sheets(cfg: Config) -> None:
    _require(cfg.source_webhook, "SOURCE_WEBHOOK")
    _require(cfg.source_token, "SOURCE_TOKEN")
    payload = airscript.call(
        cfg.source_webhook, cfg.source_token, {"action": "list"}
    )
    sheets = payload.get("sheets") if isinstance(payload, dict) else payload
    if not sheets:
        raise SystemExit("源脚本没有返回数据表列表")
    for sheet in sheets:
        fields = sheet.get("fields") or []
        print(f"SheetId={sheet.get('id')}  名称={sheet.get('name')}")
        if fields:
            print("  字段：" + "、".join(str(name) for name in fields))
    print("\n把上面的 SheetId 填到 .env 的 SOURCE_SHEET_ID")


def fetch_records(cfg: Config) -> tuple[list, list[str]]:
    _require(cfg.source_webhook, "SOURCE_WEBHOOK")
    _require(cfg.source_token, "SOURCE_TOKEN")
    if cfg.source_sheet_id in ("", None):
        raise SystemExit("缺少配置 SOURCE_SHEET_ID，可先运行 python sync.py --list-sheets")

    records: list = []
    field_order: list[str] = []
    offset = None
    seen_page_starts: set[str] = set()

    while True:
        argv: dict[str, Any] = {
            "action": "pull",
            "sheetId": cfg.source_sheet_id,
            "pageSize": cfg.source_page_size,
        }
        if cfg.source_view_id:
            argv["viewId"] = cfg.source_view_id
        if offset:
            argv["offset"] = offset

        payload = airscript.call(
            cfg.source_webhook, cfg.source_token, argv, timeout=180
        )
        if not isinstance(payload, dict):
            raise SystemExit(f"源脚本返回了无法识别的数据：{type(payload)}")

        page = payload.get("records") or []
        next_offset = payload.get("offset")
        if not field_order:
            field_order = payload.get("fields") or []

        if not isinstance(page, list):
            raise SystemExit("源脚本返回的 records 不是数组")

        if page:
            first = page[0]
            first_id = (
                str(first.get("id"))
                if isinstance(first, dict) and first.get("id") is not None
                else ""
            )
            if first_id:
                if offset and first_id in seen_page_starts:
                    logging.warning(
                        "源脚本分页未生效，返回了重复页；请更新 airscript/source_export.js 后重试"
                    )
                    break
                seen_page_starts.add(first_id)

        records.extend(page)
        logging.info("已读取 %d 条记录", len(records))

        if not page or not next_offset or next_offset == offset:
            break
        offset = next_offset

    return records, field_order


def _parse_fill_columns(raw: str) -> list[str]:
    """解析公式填充列：'F' / 'F,G' -> ['F', 'G']。"""
    letters: list[str] = []
    for part in (raw or "").replace("，", ",").split(","):
        text = part.strip().upper()
        if not text:
            continue
        if not re.fullmatch(r"[A-Z]{1,3}", text):
            raise SystemExit(f"公式填充列格式不对：{part.strip()}（应填列字母，如 F）")
        if text not in letters:
            letters.append(text)
    return letters


def push_matrix(cfg: Config, matrix: list[list[Any]]) -> None:
    _require(cfg.target_webhook, "TARGET_WEBHOOK")
    _require(cfg.target_token, "TARGET_TOKEN")

    # 目标列字母（与数据列一一对应）；为空表示从起始单元格按顺序连续写入
    target_columns = [
        part.strip().upper()
        for part in (cfg.target_columns_raw or "").split(",")
        if part.strip()
    ]
    fill_columns = _parse_fill_columns(cfg.target_fill_columns_raw)
    width = len(matrix[0]) if matrix else 0
    if target_columns and len(target_columns) != width:
        raise SystemExit(
            f"TARGET_COLUMNS 配置了 {len(target_columns)} 列，"
            f"但数据有 {width} 列，数量不一致"
        )
    overlap = [letter for letter in fill_columns if letter in target_columns]
    if overlap:
        raise SystemExit(
            f"公式填充列 {','.join(overlap)} 不能同时作为数据目标列"
            "（公式列由表格自行维护，不应写入源数据）"
        )

    total = len(matrix)
    data_row_count = total - (1 if cfg.include_header else 0)

    context: dict[str, Any] = {}
    if cfg.target_sheet_name:
        # WPS 会把 sheet_name 改名成 active_sheet，自定义表名走 thisSheetName
        context["sheet_name"] = cfg.target_sheet_name

    def call_target(argv: dict[str, Any], timeout: int = 180) -> Any:
        if cfg.target_sheet_name:
            argv["thisSheetName"] = cfg.target_sheet_name
        return airscript.call(
            cfg.target_webhook, cfg.target_token, argv, context=context, timeout=timeout
        )

    # 写入前先读出第一条数据行的公式，清空旧数据后据此重建公式列
    formulas: dict[str, str] = {}
    data_start_row = 0
    data_end_row = 0
    if fill_columns and data_row_count > 0:
        _, start_row = transform.cell_position(cfg.target_start_cell)
        data_start_row = start_row + (1 if cfg.include_header else 0)
        data_end_row = data_start_row + data_row_count - 1
        payload = call_target(
            {
                "action": "formulas",
                "columns": fill_columns,
                "row": data_start_row,
            },
            timeout=60,
        )
        raw_formulas = payload.get("formulas") if isinstance(payload, dict) else None
        if isinstance(raw_formulas, dict):
            formulas = {
                str(letter).upper(): str(value)
                for letter, value in raw_formulas.items()
                if value
            }
        missing = [letter for letter in fill_columns if letter not in formulas]
        if missing:
            logging.warning(
                "公式列 %s 在第一条数据行（第 %d 行）没有公式，已跳过自动填充",
                "、".join(missing),
                data_start_row,
            )

    for start in range(0, total, cfg.target_chunk_rows):
        chunk = matrix[start : start + cfg.target_chunk_rows]
        cell = transform.offset_cell(cfg.target_start_cell, start)
        argv: dict[str, Any] = {
            "rows": chunk,
            "startCell": cell,
            "clear": bool(cfg.target_clear and start == 0),
        }
        if target_columns:
            argv["columns"] = target_columns
        if fill_columns:
            # 清空时跳过公式列，避免把带公式的表头/模板一起清掉
            argv["skipClearColumns"] = fill_columns

        call_target(argv)
        logging.info(
            "已写入 %d/%d 行（本批 %d 行，起点 %s）",
            min(start + len(chunk), total),
            total,
            len(chunk),
            cell,
        )

    if formulas and data_row_count > 0:
        call_target(
            {
                "action": "fill",
                "columns": [letter for letter in fill_columns if letter in formulas],
                "dataStartRow": data_start_row,
                "dataEndRow": data_end_row,
                "formulas": formulas,
                "trimBelow": bool(cfg.target_clear),
            }
        )
        logging.info(
            "已自动填充公式列 %s（第 %d~%d 行）",
            "、".join(letter for letter in fill_columns if letter in formulas),
            data_start_row,
            data_end_row,
        )


def preview(matrix: list[list[Any]]) -> None:
    logging.info("共 %d 行（含表头），准备预览前 5 行：", len(matrix))
    for row in matrix[:5]:
        print(" | ".join("" if v is None else str(v) for v in row))


def run_once(cfg: Config, dry_run: bool, dump_path: str | None, max_records: int | None) -> None:
    records, field_order = fetch_records(cfg)
    if max_records:
        records = records[:max_records]

    if cfg.filter_rules:
        before = len(records)
        records = transform.filter_records(
            records, cfg.filter_rules, cfg.filter_match
        )
        logging.info("筛选后保留 %d/%d 条记录", len(records), before)

    if not records:
        logging.warning("没有可写入的记录（源表为空或筛选后为空），本次不写入目标表格")
        return

    if dump_path:
        Path(dump_path).write_text(
            json.dumps(records, ensure_ascii=False, indent=2), encoding="utf-8"
        )
        logging.info("源数据已保存到 %s", dump_path)

    rules = [
        rule for rule in (cfg.sanitize_rules or []) if isinstance(rule, dict)
    ]
    if cfg.sanitize_enabled:
        for rule in rules:
            scope = str(rule.get("source") or "全部字段")
            ops = []
            if rule.get("chars"):
                ops.append(f"删除字符 {rule['chars']!r}")
            if rule.get("trim_start"):
                ops.append(f"删除开头 {rule['trim_start']} 字符")
            if rule.get("trim_end"):
                ops.append(f"删除结尾 {rule['trim_end']} 字符")
            if rule.get("prefix"):
                ops.append(f"前缀 {rule['prefix']!r}")
            if rule.get("suffix"):
                ops.append(f"后缀 {rule['suffix']!r}")
            if ops:
                logging.info("写入前内容处理：%s（%s）", scope, "，".join(ops))

    matrix, missing = transform.records_to_matrix(
        records,
        columns=transform.parse_columns(cfg.columns_raw),
        field_order=field_order,
        include_header=cfg.include_header,
        sanitize_rules=rules if cfg.sanitize_enabled else None,
    )
    if missing:
        logging.warning("以下字段在源表中不存在，已跳过：%s", "、".join(missing))

    preview(matrix)
    if dry_run:
        logging.info("dry-run 模式，不写入目标表格")
        return

    push_matrix(cfg, matrix)
    logging.info("同步完成")


def main() -> None:
    parser = argparse.ArgumentParser(description="金山多维表格同步到 WPS 在线表格")
    parser.add_argument("--dry-run", action="store_true", help="只读取并预览，不写入")
    parser.add_argument("--dump", metavar="FILE", help="把源记录保存为 JSON")
    parser.add_argument("--max-records", type=int, help="最多同步多少条记录")
    parser.add_argument("--list-sheets", action="store_true", help="列出源表的数据表和字段")
    parser.add_argument("--loop", action="store_true", help="循环执行")
    parser.add_argument("--interval", type=int, help="循环间隔秒数，默认读 INTERVAL_SECONDS")
    args = parser.parse_args()

    logging.basicConfig(
        level=logging.INFO, format="%(asctime)s %(levelname)s %(message)s", datefmt="%H:%M:%S"
    )

    if not (BASE_DIR / ".env").exists():
        logging.warning("未找到 .env，请先复制 .env.example 为 .env 并填写配置")

    cfg = load_config()

    if args.list_sheets:
        list_sheets(cfg)
        return

    if not args.loop:
        run_once(cfg, args.dry_run, args.dump, args.max_records)
        return

    interval = args.interval or int(_env("INTERVAL_SECONDS", "300") or 300)
    while True:
        try:
            run_once(cfg, args.dry_run, args.dump, args.max_records)
        except Exception as exc:  # 循环模式下单次失败不退出
            logging.error("同步失败：%s", exc)
        logging.info("%d 秒后重试", interval)
        time.sleep(interval)


if __name__ == "__main__":
    try:
        main()
    except KeyboardInterrupt:
        sys.exit(130)
    except Exception as exc:
        logging.error("%s", exc)
        sys.exit(1)
