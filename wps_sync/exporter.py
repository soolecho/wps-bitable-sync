"""把多维表格记录导出为本地 CSV，并把图片/附件下载到本地目录。"""

from __future__ import annotations

import csv
import logging
import re
import time
from pathlib import Path
from typing import Any, Callable

import requests

from wps_sync import transform

_URL_KEYS = (
    "LinkUrl",
    "linkUrl",
    "link_url",
    "downloadUrl",
    "downloadURL",
    "download_url",
    "url",
    "URL",
)
_NAME_KEYS = (
    "FileName",
    "fileName",
    "filename",
    "file_name",
    "name",
    "Name",
)
_ID_KEYS = ("FileId", "fileId", "file_id", "id")
_MARKER_KEYS = (
    "FileId",
    "FileSize",
    "FileType",
    "ImgSize",
    "FileName",
    "LinkUrl",
)
_INVALID_FILENAME = re.compile(r'[<>:"/\\|?*\x00-\x1f]')
_WINDOWS_RESERVED = {
    "con",
    "prn",
    "aux",
    "nul",
    *(f"com{i}" for i in range(1, 10)),
    *(f"lpt{i}" for i in range(1, 10)),
}
_CONTENT_TYPE_SUFFIX = {
    "image/jpeg": ".jpg",
    "image/png": ".png",
    "image/gif": ".gif",
    "image/bmp": ".bmp",
    "image/webp": ".webp",
    "application/pdf": ".pdf",
    "text/plain": ".txt",
    "text/csv": ".csv",
    "application/zip": ".zip",
}


def _pick(mapping: dict, keys: tuple[str, ...]) -> Any:
    for key in keys:
        value = mapping.get(key)
        if value is not None and value != "":
            return value
    return None


def _has_extension(name: str) -> bool:
    suffix = Path(str(name or "")).suffix
    return 2 <= len(suffix) <= 12


def collect_attachments(value: Any) -> tuple[list[dict], int]:
    """递归找出字段值里的附件/图片，返回 (附件列表, 缺少下载链接的附件数)。"""
    found: list[dict] = []
    missing = 0

    def walk(node: Any) -> None:
        nonlocal missing
        if isinstance(node, list):
            for item in node:
                walk(item)
            return
        if not isinstance(node, dict):
            return

        url = _pick(node, _URL_KEYS)
        name = _pick(node, _NAME_KEYS)
        file_id = _pick(node, _ID_KEYS)
        marked = any(key in node for key in _MARKER_KEYS)
        # 普通超链接一般是 {text, url}，不当作附件；带扩展名的 name+url 才按附件处理
        generic = (
            not marked
            and bool(url)
            and bool(name)
            and _has_extension(str(name))
            and "text" not in node
            and "displayName" not in node
        )
        if marked or generic:
            if url:
                found.append(
                    {
                        "url": str(url),
                        "name": str(name or ""),
                        "file_id": str(file_id or ""),
                    }
                )
            else:
                missing += 1
                found.append(
                    {
                        "url": "",
                        "name": str(name or ""),
                        "file_id": str(file_id or ""),
                    }
                )
            return

        for child in node.values():
            walk(child)

    walk(value)
    return found, missing


def safe_filename(name: str, fallback: str = "附件") -> str:
    """去掉 Windows 不允许的字符，并避免保留设备名。"""
    text = _INVALID_FILENAME.sub("_", str(name or "")).strip().strip(".")
    if not text:
        text = fallback
    stem = Path(text).stem.strip().strip(".") or fallback
    suffix = Path(text).suffix
    if stem.casefold() in _WINDOWS_RESERVED:
        stem = f"_{stem}"
    return f"{stem[:110]}{suffix[:20]}"


def _unique_path(directory: Path, name: str, used: set[str]) -> Path:
    stem = Path(name).stem
    suffix = Path(name).suffix
    candidate = name
    index = 2
    while candidate.casefold() in used or (directory / candidate).exists():
        candidate = f"{stem}_{index}{suffix}"
        index += 1
    used.add(candidate.casefold())
    return directory / candidate


def _name_from_response(response: requests.Response, stem: str) -> str:
    disposition = response.headers.get("Content-Disposition") or ""
    match = re.search(r'filename\*?=(?:UTF-8\'\')?"?([^";]+)"?', disposition, re.I)
    if match:
        return safe_filename(requests.utils.unquote(match.group(1)), stem)
    content_type = (response.headers.get("Content-Type") or "").split(";")[0].strip().lower()
    return f"{stem}{_CONTENT_TYPE_SUFFIX.get(content_type, '')}"


def _download_one(
    session: requests.Session,
    attachment: dict,
    directory: Path,
    index: int,
    used: set[str],
) -> tuple[Path | None, int, str]:
    url = attachment["url"]
    name = safe_filename(
        attachment.get("name") or "", attachment.get("file_id") or f"附件{index}"
    )
    path = _unique_path(directory, name, used)
    last_error = ""
    for attempt in range(3):
        tmp = path.with_name(path.name + ".part")
        try:
            with session.get(url, stream=True, timeout=(15, 120)) as response:
                response.raise_for_status()
                if not path.suffix:
                    new_name = _name_from_response(response, path.stem)
                    if new_name != path.name:
                        used.discard(path.name.casefold())
                        path = _unique_path(directory, new_name, used)
                        tmp = path.with_name(path.name + ".part")
                expected = int(response.headers.get("Content-Length") or 0)
                encoded = bool(response.headers.get("Content-Encoding"))
                written = 0
                with open(tmp, "wb") as handle:
                    for chunk in response.iter_content(64 * 1024):
                        if chunk:
                            handle.write(chunk)
                            written += len(chunk)
                if expected and not encoded and written != expected:
                    raise OSError(f"下载不完整（{written}/{expected} 字节）")
                tmp.replace(path)
                return path, written, ""
        except Exception as exc:  # 网络错误、链接过期、写盘失败都记录后重试
            last_error = str(exc)
            try:
                if tmp.exists():
                    tmp.unlink()
            except OSError:
                pass
            if attempt < 2:
                time.sleep(1.5 * (attempt + 1))
    used.discard(path.name.casefold())
    try:
        if path.exists():
            path.unlink()
    except OSError:
        pass
    return None, 0, last_error


def _record_fields(record: Any) -> dict:
    if isinstance(record, dict):
        fields = record.get("fields")
        if isinstance(fields, dict):
            return fields
        return record
    return {}


def attachment_text(value: Any) -> str:
    """不下载附件时，把附件字段显示成文件名的文本。"""
    attachments, _ = collect_attachments(value)
    if not attachments:
        return transform.flatten(value)
    return "；".join(
        attachment.get("name") or attachment.get("file_id") or "附件"
        for attachment in attachments
    )


def export_records(
    records: list,
    fields: list[str],
    out_dir: str | Path,
    file_stem: str,
    download_attachments: bool = True,
    include_record_id: bool = True,
    log: Callable[[str], None] | None = None,
) -> dict:
    """导出记录到 CSV；附件下载到 CSV 同级的附件目录。"""
    log = log or logging.info
    out_path = Path(out_dir).expanduser().resolve()
    out_path.mkdir(parents=True, exist_ok=True)

    stem = safe_filename(file_stem, "多维表格导出")
    csv_path = _unique_path(out_path, f"{stem}.csv", set())
    attachment_dir = _unique_path(out_path, f"{stem}_附件", set())
    if download_attachments:
        attachment_dir.mkdir(parents=True, exist_ok=True)

    header = list(fields)
    if include_record_id and "记录ID" not in header:
        header.insert(0, "记录ID")

    downloaded = 0
    reused = 0
    failed = 0
    missing_url_fields: set[str] = set()
    cache: dict[str, str] = {}
    used_names: set[str] = set()
    session = requests.Session()
    session.headers.update(
        {
            "User-Agent": (
                "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120 Safari/537.36"
            )
        }
    )

    try:
        with open(csv_path, "w", newline="", encoding="utf-8-sig") as handle:
            writer = csv.writer(handle)
            writer.writerow(header)
            for row_index, record in enumerate(records, 1):
                values = _record_fields(record)
                row: list[Any] = []
                if include_record_id:
                    row.append(
                        str(record.get("id") or "") if isinstance(record, dict) else ""
                    )
                for field in fields:
                    raw = values.get(field)
                    if not download_attachments:
                        row.append(attachment_text(raw))
                        continue
                    attachments, missing = collect_attachments(raw)
                    if missing:
                        missing_url_fields.add(field)
                    if not attachments:
                        row.append(transform.flatten(raw))
                        continue

                    cells: list[str] = []
                    for file_index, attachment in enumerate(attachments, 1):
                        url = attachment["url"]
                        if not url:
                            cells.append(
                                attachment.get("name") or "附件（无下载链接）"
                            )
                            continue
                        if url in cache:
                            cells.append(cache[url])
                            reused += 1
                            continue
                        path, _size, error = _download_one(
                            session, attachment, attachment_dir, file_index, used_names
                        )
                        if path is None:
                            failed += 1
                            cells.append(url)
                            log(
                                f"附件下载失败（第 {row_index} 行，字段「{field}」）：{error}"
                            )
                            continue
                        downloaded += 1
                        relative = path.relative_to(out_path).as_posix()
                        cache[url] = relative
                        cells.append(relative)
                        if downloaded % 20 == 0:
                            log(f"已下载 {downloaded} 个附件…")
                    row.append("；".join(cells))
                writer.writerow(row)
                if row_index % 200 == 0:
                    log(f"已导出 {row_index}/{len(records)} 条记录…")
    finally:
        session.close()

    if missing_url_fields:
        log(
            "以下字段的附件没有下载链接，已按原值写入："
            + "、".join(sorted(missing_url_fields))
            + "。请确认源脚本返回的附件对象包含 LinkUrl/url"
        )

    return {
        "csv_path": str(csv_path),
        "attachment_dir": str(attachment_dir) if download_attachments else "",
        "records": len(records),
        "files": downloaded,
        "reused": reused,
        "failed": failed,
        "missing_url_fields": sorted(missing_url_fields),
    }
