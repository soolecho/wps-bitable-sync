"""把多维表格记录导出为本地 CSV，并把图片/附件下载到本地目录。"""

from __future__ import annotations

import csv
import logging
import re
import threading
import time
from concurrent.futures import FIRST_COMPLETED, ThreadPoolExecutor, wait
from pathlib import Path
from typing import Any, Callable

import requests

from wps_sync import transform

_URL_KEYS = (
    "DownloadUrl",
    "downloadUrl",
    "download_url",
    "LinkUrl",
    "linkUrl",
    "link_url",
    "downloadURL",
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
_ID_KEYS = (
    "FileId",
    "fileId",
    "FileID",
    "FileToken",
    "fileToken",
    "UploadId",
    "uploadId",
    "file_id",
    "id",
)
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
        url_key = next((key for key in _URL_KEYS if node.get(key)), "")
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
                        "url_key": str(url_key),
                    }
                )
            else:
                missing += 1
                found.append(
                    {
                        "url": "",
                        "name": str(name or ""),
                        "file_id": str(file_id or ""),
                        "url_key": "",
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


_thread_local = threading.local()


def _thread_session() -> requests.Session:
    """每个下载线程复用自己的连接，避免多线程共用 Session。"""
    session = getattr(_thread_local, "session", None)
    if session is None:
        session = requests.Session()
        session.headers.update(
            {
                "User-Agent": (
                    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                    "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120 Safari/537.36"
                )
            }
        )
        _thread_local.session = session
    return session


def _download_one(
    attachment: dict,
    directory: Path,
    index: int,
    used: set[str],
    lock: threading.Lock,
) -> tuple[Path | None, int, str]:
    url = attachment["url"]
    name = safe_filename(
        attachment.get("name") or "", attachment.get("file_id") or f"附件{index}"
    )
    with lock:
        path = _unique_path(directory, name, used)
    last_error = ""
    for attempt in range(3):
        tmp = path.with_name(path.name + ".part")
        try:
            with _thread_session().get(
                url, stream=True, timeout=(15, 120)
            ) as response:
                response.raise_for_status()
                if not path.suffix:
                    new_name = _name_from_response(response, path.stem)
                    if new_name != path.name:
                        with lock:
                            used.discard(path.name.casefold())
                            path = _unique_path(directory, new_name, used)
                        tmp = path.with_name(path.name + ".part")
                expected = int(response.headers.get("Content-Length") or 0)
                encoded = bool(response.headers.get("Content-Encoding"))
                content_type = (
                    response.headers.get("Content-Type") or ""
                ).lower()
                written = 0
                head = b""
                with open(tmp, "wb") as handle:
                    for chunk in response.iter_content(64 * 1024):
                        if chunk:
                            if not head:
                                head = chunk[:200]
                            handle.write(chunk)
                            written += len(chunk)
                lowered = head.lstrip().lower()
                if (
                    "text/html" in content_type
                    or lowered.startswith(b"<!doctype")
                    or lowered.startswith(b"<html")
                ):
                    raise OSError(
                        "链接返回网页而不是文件（可能需要登录或链接已过期）；"
                        "请重新粘贴最新版 airscript/source_export.js"
                    )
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
    with lock:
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


_EMBEDDABLE_IMAGE_SUFFIXES = {".png", ".jpg", ".jpeg"}


def _is_embeddable_image(path: Path | None) -> bool:
    return bool(
        path
        and path.suffix.lower() in _EMBEDDABLE_IMAGE_SUFFIXES
        and path.exists()
    )


def _cell_text(items: list[dict], out_path: Path) -> str:
    parts: list[str] = []
    for item in items:
        path = item.get("path")
        if path:
            parts.append(path.relative_to(out_path).as_posix())
        elif item.get("url"):
            parts.append(item["url"])
        else:
            parts.append(item.get("name") or "附件")
    return "；".join(parts)


def _write_csv(
    file_path: Path,
    header: list[str],
    rows: list[list[Any]],
    out_path: Path,
    log: Callable[[str], None],
    should_stop: Callable[[], bool] | None = None,
) -> None:
    with open(file_path, "w", newline="", encoding="utf-8-sig") as handle:
        writer = csv.writer(handle)
        writer.writerow(header)
        for row_index, row in enumerate(rows, 1):
            if should_stop and row_index % 200 == 0 and should_stop():
                raise InterruptedError("已停止导出")
            output: list[Any] = []
            for cell in row:
                if isinstance(cell, dict) and "attachments" in cell:
                    output.append(_cell_text(cell["attachments"], out_path))
                else:
                    output.append(cell)
            writer.writerow(output)
            if row_index % 200 == 0:
                log(f"已导出 {row_index}/{len(rows)} 条记录…")


def _write_xlsx(
    file_path: Path,
    header: list[str],
    rows: list[list[Any]],
    out_path: Path,
    log: Callable[[str], None],
    should_stop: Callable[[], bool] | None = None,
) -> int:
    try:
        from openpyxl import Workbook
        from openpyxl.comments import Comment
        from openpyxl.drawing.image import Image as XLImage
        from openpyxl.styles import Alignment, Font
        from openpyxl.utils import get_column_letter
    except ImportError as exc:  # 打包时漏了依赖也能给出明确提示
        raise RuntimeError(
            "缺少 openpyxl/Pillow，无法导出 Excel；请重新安装最新版软件"
        ) from exc

    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "导出数据"
    if len(header) > 16384:
        raise RuntimeError("字段数量超过 Excel 最大列数 16384")
    if len(rows) + 1 > 1048576:
        raise RuntimeError("记录数量超过 Excel 最大行数 1048576")
    sheet.append(header)
    for cell in sheet[1]:
        cell.font = Font(bold=True)
        cell.alignment = Alignment(vertical="center")
    sheet.freeze_panes = "A2"
    image_columns: set[int] = set()
    embedded = 0

    for row_index, row in enumerate(rows, 2):
        if should_stop and row_index % 200 == 0 and should_stop():
            raise InterruptedError("已停止导出")
        for col_index, value in enumerate(row, 1):
            cell = sheet.cell(row=row_index, column=col_index)
            if isinstance(value, dict) and "attachments" in value:
                items = value["attachments"]
                images = [item for item in items if _is_embeddable_image(item.get("path"))]
                if images:
                    first = images[0]
                    try:
                        image = XLImage(str(first["path"]))
                        max_width, max_height = 120, 90
                        if image.width and image.height:
                            scale = min(
                                1.0,
                                max_width / image.width,
                                max_height / image.height,
                            )
                            image.width = int(image.width * scale)
                            image.height = int(image.height * scale)
                        sheet.add_image(image, cell.coordinate)
                        embedded += 1
                        image_columns.add(col_index)
                        letter = get_column_letter(col_index)
                        current_width = sheet.column_dimensions[letter].width or 8.43
                        sheet.column_dimensions[letter].width = max(
                            current_width, (image.width or 80) / 7 + 3
                        )
                        current_height = sheet.row_dimensions[row_index].height or 15
                        sheet.row_dimensions[row_index].height = max(
                            current_height, (image.height or 60) * 0.75 + 5
                        )
                        extra = [
                            item.get("name")
                            or (item["path"].name if item.get("path") else "附件")
                            for item in items[1:]
                        ]
                        if extra:
                            cell.comment = Comment(
                                "其余附件：\n" + "\n".join(extra), "导出"
                            )
                        cell.value = ""
                        cell.alignment = Alignment(vertical="center", wrap_text=True)
                        continue
                    except Exception as exc:
                        log(f"第 {row_index} 行第 {col_index} 列图片嵌入失败：{exc}")

                names = []
                for item in items:
                    path = item.get("path")
                    names.append(
                        path.name
                        if path
                        else (item.get("name") or item.get("url") or "附件")
                    )
                cell.value = "\n".join(names)
                cell.alignment = Alignment(vertical="center", wrap_text=True)
                first_path = next(
                    (item["path"] for item in items if item.get("path")), None
                )
                if first_path:
                    try:
                        cell.hyperlink = first_path.resolve().as_uri()
                        cell.font = Font(color="0563C1", underline="single")
                    except OSError:
                        pass
            else:
                cell.value = "" if value is None else str(value)
                cell.alignment = Alignment(vertical="center", wrap_text=True)

    for col_index, title in enumerate(header, 1):
        if col_index in image_columns:
            continue
        letter = get_column_letter(col_index)
        width = sheet.column_dimensions[letter].width or 8.43
        sheet.column_dimensions[letter].width = max(width, 18)
    try:
        sheet.auto_filter.ref = sheet.dimensions
    except Exception:
        pass
    workbook.save(file_path)
    log(f"Excel 已保存：{file_path}，嵌入 {embedded} 张图片")
    return embedded


def export_records(
    records: list,
    fields: list[str],
    out_dir: str | Path,
    file_stem: str,
    download_attachments: bool = True,
    include_record_id: bool = True,
    download_threads: int = 1,
    file_format: str = "csv",
    max_attachments: int = 2000,
    log: Callable[[str], None] | None = None,
    should_stop: Callable[[], bool] | None = None,
) -> dict:
    """导出记录到 CSV 或 Excel；附件下载到同级附件目录。"""
    log = log or logging.info
    file_format = "xlsx" if str(file_format).lower() == "xlsx" else "csv"
    out_path = Path(out_dir).expanduser().resolve()
    out_path.mkdir(parents=True, exist_ok=True)

    stem = safe_filename(file_stem, "多维表格导出")
    suffix = ".xlsx" if file_format == "xlsx" else ".csv"
    file_path = _unique_path(out_path, f"{stem}{suffix}", set())
    attachment_dir = _unique_path(out_path, f"{stem}_附件", set())
    if download_attachments:
        attachment_dir.mkdir(parents=True, exist_ok=True)

    header = list(fields)
    if include_record_id and "记录ID" not in header:
        header.insert(0, "记录ID")

    # 第一遍：整理每行内容，附件单元格先保留附件列表，并收集去重后的下载任务
    plans: list[list[Any]] = []
    tasks: dict[str, dict] = {}
    total_refs = 0
    missing_url_fields: set[str] = set()
    missing_direct_fields: set[str] = set()
    for record_index, record in enumerate(records):
        if should_stop and record_index % 500 == 0 and should_stop():
            raise InterruptedError("已停止导出")
        values = _record_fields(record)
        row_index = len(plans) + 1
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
            row.append(attachments)
            for attachment in attachments:
                url = attachment["url"]
                if not url:
                    continue
                if not str(attachment.get("url_key") or "").lower().startswith(
                    "download"
                ):
                    missing_direct_fields.add(field)
                total_refs += 1
                if url not in tasks:
                    tasks[url] = {
                        "attachment": attachment,
                        "row": row_index,
                        "field": field,
                    }
        plans.append(row)

    # 第二遍：按设置的并发数下载附件（相同链接只下载一次）
    downloaded = 0
    failed = 0
    failure_logged = 0
    results: dict[str, tuple[Path | None, str]] = {}
    used_names: set[str] = set()
    lock = threading.Lock()
    workers = max(1, min(32, int(download_threads or 1)))

    def note_failure(task: dict, error: str) -> None:
        nonlocal failure_logged
        failure_logged += 1
        if failure_logged <= 20:
            log(
                f"附件下载失败（第 {task['row']} 行，"
                f"字段「{task['field']}」）：{error}"
            )
        elif failure_logged == 21:
            log("失败提示已超过 20 条，后续失败不再逐条提示，CSV 中会保留原链接")

    if max_attachments and len(tasks) > max_attachments:
        log(
            f"附件共 {len(tasks)} 个，超过下载上限 {max_attachments}；"
            "本次只写入链接/文件名，不下载附件。"
            "请调高「附件上限」或按区县/日期分批导出。"
        )
        tasks = {}

    if tasks:
        log(f"开始下载 {len(tasks)} 个附件（并发 {workers}）")
        if missing_direct_fields:
            log(
                "以下字段的附件没有 DownloadUrl 直链，仍在使用网页链接："
                + "、".join(sorted(missing_direct_fields))
                + "；请重新粘贴最新版 airscript/source_export.js"
            )
        if workers == 1:
            for index, (url, task) in enumerate(tasks.items(), 1):
                if should_stop and should_stop():
                    raise InterruptedError("已停止导出")
                path, _size, error = _download_one(
                    task["attachment"], attachment_dir, index, used_names, lock
                )
                results[url] = (path, error)
                if path is not None:
                    downloaded += 1
                else:
                    failed += 1
                    note_failure(task, error)
                if index % 20 == 0:
                    log(f"已处理 {index}/{len(tasks)} 个附件…")
        else:
            with ThreadPoolExecutor(max_workers=workers) as pool:
                iterator = iter(enumerate(tasks.items(), 1))
                pending: dict = {}
                processed = 0

                def submit_next() -> bool:
                    try:
                        index, (url, task) = next(iterator)
                    except StopIteration:
                        return False
                    future = pool.submit(
                        _download_one,
                        task["attachment"],
                        attachment_dir,
                        index,
                        used_names,
                        lock,
                    )
                    pending[future] = (url, task)
                    return True

                for _ in range(min(len(tasks), workers * 2)):
                    if not submit_next():
                        break

                while pending:
                    if should_stop and should_stop():
                        for future in pending:
                            future.cancel()
                        raise InterruptedError("已停止导出")
                    done, _ = wait(pending, return_when=FIRST_COMPLETED)
                    for future in done:
                        url, task = pending.pop(future)
                        try:
                            path, _size, error = future.result()
                        except Exception as exc:  # 兜底，避免单个任务中断整批
                            path, error = None, str(exc)
                        results[url] = (path, error)
                        processed += 1
                        if path is not None:
                            downloaded += 1
                        else:
                            failed += 1
                            note_failure(task, error)
                        if processed % 20 == 0:
                            log(f"已处理 {processed}/{len(tasks)} 个附件…")
                    while len(pending) < workers * 2 and submit_next():
                        pass

    if failed:
        log(f"附件下载完成：成功 {downloaded} 个，失败 {failed} 个")

    rendered_rows: list[list[Any]] = []
    for row in plans:
        output: list[Any] = []
        for cell in row:
            if not isinstance(cell, list):
                output.append(cell)
                continue
            items: list[dict] = []
            for attachment in cell:
                url = attachment["url"]
                if not url:
                    items.append(
                        {
                            "path": None,
                            "name": attachment.get("name") or "附件（无下载链接）",
                            "url": "",
                        }
                    )
                    continue
                path, _error = results.get(url, (None, ""))
                items.append(
                    {
                        "path": path,
                        "name": attachment.get("name")
                        or (path.name if path else ""),
                        "url": url,
                    }
                )
            output.append({"attachments": items})
        rendered_rows.append(output)

    embedded_images = 0
    try:
        if file_format == "xlsx":
            embedded_images = _write_xlsx(
                file_path, header, rendered_rows, out_path, log, should_stop
            )
        else:
            _write_csv(
                file_path, header, rendered_rows, out_path, log, should_stop
            )
    except InterruptedError:
        file_path.unlink(missing_ok=True)
        raise

    if missing_url_fields:
        log(
            "以下字段的附件没有下载链接，已按文件名写入："
            + "、".join(sorted(missing_url_fields))
            + "。请确认源脚本返回的附件对象包含 LinkUrl/url"
        )

    return {
        "file_path": str(file_path),
        "file_format": file_format,
        "attachment_dir": str(attachment_dir) if download_attachments else "",
        "records": len(records),
        "files": downloaded,
        "reused": max(0, total_refs - len(tasks)),
        "failed": failed,
        "images_embedded": embedded_images,
        "missing_url_fields": sorted(missing_url_fields),
    }
