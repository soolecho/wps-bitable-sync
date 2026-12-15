#!/usr/bin/env python3
"""多维表格同步助手 —— PyQt6 图形界面。

功能：
    1. 填写源 / 目标 AirScript 的 Webhook 链接、令牌、数据表与写入位置；
    2. 读取源表字段，按行勾选要同步的字段并自定义目标表头、调整顺序；
    3. 软件自身按「周几 + 多个时间点」或「时间段 + 间隔」触发定时同步；
    4. 关闭窗口时缩到系统托盘，后台继续执行定时任务。
"""

from __future__ import annotations

import json
import logging
import re
import sys
import tempfile
import threading
from datetime import datetime
from pathlib import Path
from types import SimpleNamespace
from typing import Any

from PyQt6.QtCore import (
    QLineF,
    QLockFile,
    QPointF,
    QRectF,
    QSettings,
    Qt,
    QThread,
    QTime,
    QTimer,
    pyqtSignal,
)
from PyQt6.QtGui import (
    QBrush,
    QColor,
    QFont,
    QIcon,
    QLinearGradient,
    QPainter,
    QPalette,
    QPen,
    QPixmap,
    QPolygonF,
)
from PyQt6.QtNetwork import QLocalServer, QLocalSocket
from PyQt6.QtWidgets import (
    QAbstractItemView,
    QApplication,
    QCheckBox,
    QComboBox,
    QFileDialog,
    QFormLayout,
    QGridLayout,
    QGroupBox,
    QHBoxLayout,
    QHeaderView,
    QInputDialog,
    QLabel,
    QLineEdit,
    QListWidget,
    QMainWindow,
    QMenu,
    QMessageBox,
    QPlainTextEdit,
    QPushButton,
    QSpinBox,
    QSystemTrayIcon,
    QTableWidget,
    QTableWidgetItem,
    QTabWidget,
    QTimeEdit,
    QVBoxLayout,
    QWidget,
)

import sync
from wps_sync import airscript, exporter, transform
from wps_sync.scheduler import WEEKDAY_NAMES, ScheduleConfig, Scheduler

BASE_DIR = Path(__file__).resolve().parent
CONFIG_FILE = BASE_DIR / "config.json"
PROFILE_DIR = BASE_DIR / "configs"
DEFAULT_PROFILE = "默认"

APP_NAME = "多维表格同步助手 by 春风予LU"
SERVER_NAME = "WpsBitableSync.Activate"

# --------------------------------------------------------------------------- #
# 主题（浅色 / 深色 / 跟随系统）
# --------------------------------------------------------------------------- #

THEME_AUTO = "auto"
THEME_LIGHT = "light"
THEME_DARK = "dark"


def is_system_dark() -> bool:
    """判断系统当前是否为深色外观。"""
    if sys.platform == "win32":
        try:
            import winreg

            key = winreg.OpenKey(
                winreg.HKEY_CURRENT_USER,
                r"Software\Microsoft\Windows\CurrentVersion\Themes\Personalize",
            )
            try:
                value, _ = winreg.QueryValueEx(key, "AppsUseLightTheme")
            finally:
                key.Close()
            return int(value) == 0
        except OSError:
            pass
    app = QApplication.instance()
    if app is None:
        return False
    return app.palette().color(QPalette.ColorRole.Window).lightness() < 128


def resolve_dark(mode: str) -> bool:
    if mode == THEME_DARK:
        return True
    if mode == THEME_LIGHT:
        return False
    return is_system_dark()


def build_palette(dark: bool) -> QPalette:
    palette = QPalette()
    if dark:
        window = QColor("#151a24")
        base = QColor("#1b2130")
        alt = QColor("#202838")
        button = QColor("#232b3b")
        text = QColor("#e6ebf5")
        disabled = QColor("#6b768c")
        highlight = QColor("#3b82f6")
    else:
        window = QColor("#f2f5fa")
        base = QColor("#ffffff")
        alt = QColor("#f7f9fc")
        button = QColor("#ffffff")
        text = QColor("#1f2937")
        disabled = QColor("#a7adba")
        highlight = QColor("#2f7cf6")

    palette.setColor(QPalette.ColorRole.Window, window)
    palette.setColor(QPalette.ColorRole.WindowText, text)
    palette.setColor(QPalette.ColorRole.Base, base)
    palette.setColor(QPalette.ColorRole.AlternateBase, alt)
    palette.setColor(QPalette.ColorRole.Text, text)
    palette.setColor(QPalette.ColorRole.Button, button)
    palette.setColor(QPalette.ColorRole.ButtonText, text)
    palette.setColor(QPalette.ColorRole.BrightText, QColor("#ffffff"))
    palette.setColor(QPalette.ColorRole.Highlight, highlight)
    palette.setColor(QPalette.ColorRole.HighlightedText, QColor("#ffffff"))
    palette.setColor(QPalette.ColorRole.ToolTipBase, base)
    palette.setColor(QPalette.ColorRole.ToolTipText, text)
    palette.setColor(QPalette.ColorRole.PlaceholderText, disabled)
    for role in (
        QPalette.ColorRole.WindowText,
        QPalette.ColorRole.Text,
        QPalette.ColorRole.ButtonText,
    ):
        palette.setColor(QPalette.ColorGroup.Disabled, role, disabled)
    return palette


def make_stylesheet(dark: bool) -> str:
    if dark:
        return """
QWidget { color: #e6ebf5; }
QMainWindow { background: #151a24; }
QTabWidget::pane { border: 1px solid #2d3648; border-radius: 6px; background: #1b2130; }
QTabBar::tab { padding: 8px 20px; color: #9aa7bd; background: transparent; }
QTabBar::tab:selected { color: #8fc0ff; font-weight: 600; }
QTabBar::tab:hover { color: #cfd8e8; }
QGroupBox { font-weight: 600; border: 1px solid #2d3648; border-radius: 6px;
            margin-top: 14px; background: #1b2130; }
QGroupBox::title { subcontrol-origin: margin; left: 12px; padding: 0 4px; color: #cfd8e8; }
QLabel { color: #e6ebf5; background: transparent; }
QLineEdit, QComboBox, QSpinBox, QTimeEdit {
    padding: 5px 8px; border: 1px solid #39445a; border-radius: 4px;
    background: #232b3b; color: #e6ebf5;
    selection-background-color: #3b82f6; selection-color: #ffffff;
}
QLineEdit:focus, QComboBox:focus, QSpinBox:focus, QTimeEdit:focus { border-color: #6ea8ff; }
QLineEdit:disabled, QComboBox:disabled, QSpinBox:disabled { color: #6b768c; }
QComboBox QAbstractItemView { background: #232b3b; color: #e6ebf5; border: 1px solid #39445a;
                              selection-background-color: #2f7cf6; selection-color: #ffffff; }
QPushButton { padding: 6px 14px; border: 1px solid #39445a; border-radius: 4px;
              background: #232b3b; color: #dbe3f0; }
QPushButton:hover { border-color: #6ea8ff; color: #8fc0ff; }
QPushButton:disabled { color: #6b768c; background: #1d2432; }
QPushButton#primary { background: #3b82f6; border-color: #3b82f6; color: #ffffff; font-weight: 600; }
QPushButton#primary:hover { background: #2f74e8; color: #ffffff; }
QPlainTextEdit { border: 1px solid #2d3648; border-radius: 6px;
                 background: #0f141f; color: #cdd6e6; }
QTableWidget { border: 1px solid #2d3648; border-radius: 6px; background: #1b2130;
               color: #e6ebf5; gridline-color: #2a3345; alternate-background-color: #202838; }
QHeaderView::section { background: #232b3b; color: #c4cede; border: none;
                       border-bottom: 1px solid #2d3648; padding: 6px; font-weight: 600; }
QListWidget { border: 1px solid #39445a; border-radius: 6px; background: #232b3b; color: #e6ebf5; }
QCheckBox, QRadioButton { color: #e6ebf5; background: transparent; }
QMenu { background: #232b3b; color: #e6ebf5; border: 1px solid #39445a; }
QMenu::item:selected { background: #2f7cf6; color: #ffffff; }
QMenu::separator { height: 1px; background: #39445a; margin: 4px 8px; }
QStatusBar { color: #9aa7bd; background: #151a24; }
QToolTip { background: #232b3b; color: #e6ebf5; border: 1px solid #39445a; }
"""
    return """
QWidget { color: #1f2937; }
QMainWindow { background: #f2f5fa; }
QTabWidget::pane { border: 1px solid #d9dee9; border-radius: 6px; background: #ffffff; }
QTabBar::tab { padding: 8px 20px; color: #57606f; background: transparent; }
QTabBar::tab:selected { color: #2f7cf6; font-weight: 600; }
QTabBar::tab:hover { color: #1f2937; }
QGroupBox { font-weight: 600; border: 1px solid #d9dee9; border-radius: 6px;
            margin-top: 14px; background: #ffffff; }
QGroupBox::title { subcontrol-origin: margin; left: 12px; padding: 0 4px; color: #2f3b52; }
QLabel { color: #1f2937; background: transparent; }
QLineEdit, QComboBox, QSpinBox, QTimeEdit {
    padding: 5px 8px; border: 1px solid #cfd6e3; border-radius: 4px;
    background: #ffffff; color: #1f2937;
    selection-background-color: #2f7cf6; selection-color: #ffffff;
}
QLineEdit:focus, QComboBox:focus, QSpinBox:focus, QTimeEdit:focus { border-color: #2f7cf6; }
QLineEdit:disabled, QComboBox:disabled, QSpinBox:disabled { color: #a7adba; }
QComboBox QAbstractItemView { background: #ffffff; color: #1f2937; border: 1px solid #cfd6e3;
                              selection-background-color: #2f7cf6; selection-color: #ffffff; }
QPushButton { padding: 6px 14px; border: 1px solid #cfd6e3; border-radius: 4px;
              background: #ffffff; color: #1f2937; }
QPushButton:hover { border-color: #2f7cf6; color: #2f7cf6; }
QPushButton:disabled { color: #a7adba; background: #f2f4f8; }
QPushButton#primary { background: #2f7cf6; border-color: #2f7cf6; color: #ffffff; font-weight: 600; }
QPushButton#primary:hover { background: #1f6be4; color: #ffffff; }
QPlainTextEdit { border: 1px solid #d9dee9; border-radius: 6px;
                 background: #0f172a; color: #d7e0ef; }
QTableWidget { border: 1px solid #d9dee9; border-radius: 6px; background: #ffffff;
               color: #1f2937; gridline-color: #e8ecf3; alternate-background-color: #f7f9fc; }
QHeaderView::section { background: #f2f5fa; color: #3b4557; border: none;
                       border-bottom: 1px solid #d9dee9; padding: 6px; font-weight: 600; }
QListWidget { border: 1px solid #cfd6e3; border-radius: 6px; background: #ffffff; color: #1f2937; }
QCheckBox, QRadioButton { color: #1f2937; background: transparent; }
QMenu { background: #ffffff; color: #1f2937; border: 1px solid #d9dee9; }
QMenu::item:selected { background: #e6efff; color: #1f5fd0; }
QMenu::separator { height: 1px; background: #e8ecf3; margin: 4px 8px; }
QStatusBar { color: #57606f; background: #f2f5fa; }
QToolTip { background: #ffffff; color: #1f2937; border: 1px solid #cfd6e3; }
"""


def apply_theme(app: QApplication, mode: str) -> bool:
    """按 theme 设置应用调色板与样式，返回是否深色。"""
    dark = resolve_dark(mode)
    app.setPalette(build_palette(dark))
    app.setStyleSheet(make_stylesheet(dark))
    return dark


# --------------------------------------------------------------------------- #
# 配置读写
# --------------------------------------------------------------------------- #


def default_app_config() -> dict:
    return {
        "source": {
            "webhook": "",
            "token": "",
            "sheet_id": "",
            "sheet_name": "",
            "view_id": "",
            "page_size": 200,
        },
        "target": {
            "webhook": "",
            "token": "",
            "sheet_name": "",
            "start_cell": "A1",
            "clear": True,
            "chunk_rows": 50,
            "fill_columns": "",
            "attachment_mode": "text",
            "sanitize_enabled": False,
            "sanitize_rules": [],
        },
        "include_header": True,
        "mapping": [],
        "filter_enabled": False,
        "filter_match": "all",
        "filters": [],
        "export": {
            "directory": "",
            "format": "csv",
            "download_attachments": True,
            "download_threads": 3,
            "max_attachments": 2000,
            "include_record_id": True,
            "apply_filter": True,
            "fields": [],
        },
        "schedule": ScheduleConfig().to_dict(),
    }


def load_app_config(path: Path = CONFIG_FILE) -> dict:
    config = default_app_config()
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return config
    if not isinstance(data, dict):
        return config

    for key, default in config.items():
        if isinstance(default, dict):
            incoming = data.get(key)
            if isinstance(incoming, dict):
                for sub_key in default:
                    if sub_key in incoming:
                        default[sub_key] = incoming[sub_key]
        elif isinstance(default, list):
            if isinstance(data.get(key), list):
                config[key] = data[key]
        elif data.get(key) is not None:
            config[key] = data[key]
    return config


# --------------------------------------------------------------------------- #
# 多套配置文件
# --------------------------------------------------------------------------- #


def profile_path(name: str) -> Path:
    """配置名 -> 文件路径；「默认」对应项目根目录的 config.json。"""
    if not name or name == DEFAULT_PROFILE:
        return CONFIG_FILE
    return PROFILE_DIR / f"{name}.json"


def list_profiles() -> list[str]:
    names = [DEFAULT_PROFILE]
    try:
        names.extend(sorted(path.stem for path in PROFILE_DIR.glob("*.json")))
    except OSError:
        pass
    return names


def sanitize_profile_name(name: str) -> str:
    cleaned = re.sub(r'[<>:"/\\|?*\r\n\t]', "_", str(name or "")).strip().strip(".")
    return cleaned[:60]


def column_letter(index: int) -> str:
    """1 -> A，27 -> AA。"""
    letters = ""
    number = max(1, int(index))
    while number > 0:
        number, remainder = divmod(number - 1, 26)
        letters = chr(65 + remainder) + letters
    return letters


# --------------------------------------------------------------------------- #
# 应用图标（代码绘制，随软件内置，不依赖外部图片文件）
# --------------------------------------------------------------------------- #


def make_app_icon() -> QIcon:
    icon = QIcon()
    for size in (16, 24, 32, 48, 64, 128, 256):
        pixmap = QPixmap(size, size)
        pixmap.fill(QColor(0, 0, 0, 0))
        painter = QPainter(pixmap)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)

        gradient = QLinearGradient(0, 0, size, size)
        gradient.setColorAt(0.0, QColor("#2f7cf6"))
        gradient.setColorAt(1.0, QColor("#11b39f"))
        painter.setPen(Qt.PenStyle.NoPen)
        painter.setBrush(QBrush(gradient))
        radius = size * 0.24
        painter.drawRoundedRect(QRectF(0, 0, size, size), radius, radius)

        pen = QPen(QColor("#ffffff"))
        pen.setWidthF(max(1.4, size * 0.085))
        pen.setCapStyle(Qt.PenCapStyle.RoundCap)
        pen.setJoinStyle(Qt.PenJoinStyle.RoundJoin)
        painter.setPen(pen)
        painter.setBrush(QBrush(QColor("#ffffff")))

        y_top = size * 0.37
        y_bottom = size * 0.63
        x_left = size * 0.25
        x_right = size * 0.75
        head = size * 0.11

        painter.drawLine(QLineF(x_left, y_top, x_right - head * 0.55, y_top))
        painter.drawPolygon(
            QPolygonF(
                [
                    QPointF(x_right, y_top),
                    QPointF(x_right - head, y_top - head * 0.62),
                    QPointF(x_right - head, y_top + head * 0.62),
                ]
            )
        )
        painter.drawLine(QLineF(x_right, y_bottom, x_left + head * 0.55, y_bottom))
        painter.drawPolygon(
            QPolygonF(
                [
                    QPointF(x_left, y_bottom),
                    QPointF(x_left + head, y_bottom - head * 0.62),
                    QPointF(x_left + head, y_bottom + head * 0.62),
                ]
            )
        )
        painter.end()
        icon.addPixmap(pixmap)
    return icon


# --------------------------------------------------------------------------- #
# 后台任务
# --------------------------------------------------------------------------- #


class QtLogHandler(logging.Handler):
    """把 logging 记录转发到界面日志区。"""

    def __init__(self, emit_func) -> None:
        super().__init__()
        self._emit = emit_func

    def emit(self, record: logging.LogRecord) -> None:
        try:
            self._emit(self.format(record))
        except RuntimeError:
            pass


class SyncWorker(QThread):
    def __init__(
        self,
        config: sync.Config,
        name: str = "",
        reason: str = "",
        parent=None,
    ) -> None:
        super().__init__(parent)
        self.config = config
        self.name = name
        self.reason = reason
        self.ok: bool | None = None
        self.message = ""
        self.stop_event = threading.Event()

    def stop(self) -> None:
        self.stop_event.set()

    def run(self) -> None:
        try:
            sync.run_once(
                self.config,
                dry_run=False,
                dump_path=None,
                max_records=None,
                should_stop=self.stop_event.is_set,
            )
            self.ok = True
            self.message = "同步完成"
        except InterruptedError:
            logging.warning("同步已停止")
            self.ok = False
            self.message = "已停止同步"
        except (Exception, SystemExit) as exc:
            logging.error("同步失败：%s", exc)
            self.ok = False
            self.message = str(exc)


class FetchWorker(QThread):
    done = pyqtSignal(object)
    failed = pyqtSignal(str)

    def __init__(self, webhook: str, token: str, parent=None) -> None:
        super().__init__(parent)
        self.webhook = webhook
        self.token = token

    def run(self) -> None:
        try:
            payload = airscript.call(self.webhook, self.token, {"action": "list"})
            self.done.emit(payload)
        except Exception as exc:  # 网络或脚本错误都反馈到界面
            self.failed.emit(str(exc))


class TargetSheetsWorker(QThread):
    done = pyqtSignal(object)
    failed = pyqtSignal(str)

    def __init__(self, webhook: str, token: str, parent=None) -> None:
        super().__init__(parent)
        self.webhook = webhook
        self.token = token

    def run(self) -> None:
        try:
            payload = airscript.call(
                self.webhook, self.token, {"action": "list"}
            )
            self.done.emit(payload)
        except Exception as exc:
            self.failed.emit(str(exc))


class TargetColumnsWorker(QThread):
    done = pyqtSignal(object)
    failed = pyqtSignal(str)

    def __init__(
        self, webhook: str, token: str, sheet_name: str, parent=None
    ) -> None:
        super().__init__(parent)
        self.webhook = webhook
        self.token = token
        self.sheet_name = sheet_name

    def run(self) -> None:
        try:
            argv: dict[str, Any] = {"action": "columns"}
            context: dict[str, Any] = {}
            if self.sheet_name:
                argv["thisSheetName"] = self.sheet_name
                context["sheet_name"] = self.sheet_name
            payload = airscript.call(
                self.webhook, self.token, argv, context=context or None
            )
            self.done.emit(payload)
        except Exception as exc:
            self.failed.emit(str(exc))


class ExportWorker(QThread):
    def __init__(
        self,
        webhook: str,
        token: str,
        sheet_id: str,
        view_id: str,
        page_size: int,
        fields: list[str],
        out_dir: str,
        file_stem: str,
        file_format: str,
        download_attachments: bool,
        download_threads: int,
        max_attachments: int,
        include_record_id: bool,
        filter_rules: list[dict],
        filter_match: str,
        parent=None,
    ) -> None:
        super().__init__(parent)
        self.webhook = webhook
        self.token = token
        self.sheet_id = sheet_id
        self.view_id = view_id
        self.page_size = page_size
        self.fields = fields
        self.out_dir = out_dir
        self.file_stem = file_stem
        self.file_format = file_format
        self.download_attachments = download_attachments
        self.download_threads = download_threads
        self.max_attachments = max_attachments
        self.include_record_id = include_record_id
        self.filter_rules = filter_rules
        self.filter_match = filter_match
        self.ok: bool | None = None
        self.message = ""
        self.file_path = ""
        self.stop_event = threading.Event()

    def stop(self) -> None:
        self.stop_event.set()

    def run(self) -> None:
        try:
            source = SimpleNamespace(
                source_webhook=self.webhook,
                source_token=self.token,
                source_sheet_id=self.sheet_id,
                source_view_id=self.view_id,
                source_page_size=self.page_size,
            )
            records, _ = sync.fetch_records(
                source,
                with_attachment_urls=self.download_attachments,
                attachment_fields=self.fields,
                should_stop=self.stop_event.is_set,
            )
            before = len(records)
            if self.filter_rules:
                records = transform.filter_records(
                    records, self.filter_rules, self.filter_match
                )
                logging.info("导出前筛选：保留 %d/%d 条记录", len(records), before)
            if not records:
                self.ok = False
                self.message = "没有可导出的记录（源表为空或筛选后为空）"
                return

            stats = exporter.export_records(
                records,
                self.fields,
                self.out_dir,
                self.file_stem,
                download_attachments=self.download_attachments,
                include_record_id=self.include_record_id,
                download_threads=self.download_threads,
                file_format=self.file_format,
                max_attachments=self.max_attachments,
                should_stop=self.stop_event.is_set,
            )
            self.ok = True
            self.file_path = stats["file_path"]
            message = f"已导出 {stats['records']} 条记录"
            if self.download_attachments:
                message += f"，下载 {stats['files']} 个附件"
                if stats["failed"]:
                    message += f"，{stats['failed']} 个失败"
            if stats.get("images_embedded"):
                message += f"，嵌入 {stats['images_embedded']} 张图片"
            self.message = message
        except InterruptedError:
            logging.warning("导出已停止")
            self.ok = False
            self.message = "已停止导出"
        except (Exception, SystemExit) as exc:
            logging.error("导出失败：%s", exc)
            self.ok = False
            self.message = str(exc)


# --------------------------------------------------------------------------- #
# 主窗口
# --------------------------------------------------------------------------- #


def normalize_mapping_entries(entries: object) -> list[dict]:
    """把配置里的字段映射统一成 enabled/source/target_col/target_name。"""
    result: list[dict] = []
    if not isinstance(entries, list):
        return result
    for item in entries:
        if not isinstance(item, dict):
            continue
        name = str(item.get("source") or "").strip()
        if not name:
            continue
        target_col = str(item.get("target_col") or "").strip().upper()
        target_name = str(item.get("target_name") or "").strip()
        # 兼容旧配置：target 曾经表示目标表头名称
        legacy = str(item.get("target") or "").strip()
        if not target_col and re.fullmatch(r"[A-Za-z]{1,3}", legacy):
            target_col = legacy.upper()
        elif not target_name and legacy:
            target_name = legacy
        if not target_name and not target_col:
            target_name = name
        result.append(
            {
                "enabled": bool(item.get("enabled", True)),
                "source": name,
                "target_col": target_col,
                "target_name": target_name,
            }
        )
    return result


def mapping_values(entries: list[dict]) -> tuple[str, str]:
    """返回 (COLUMNS 配置, 目标列字母配置)。"""
    parts: list[str] = []
    columns: list[str] = []
    for entry in entries:
        if not entry.get("enabled", True):
            continue
        source = str(entry.get("source") or "").strip()
        if not source:
            continue
        name = str(entry.get("target_name") or source).strip() or source
        parts.append(f"{source}={name}" if name != source else source)
        columns.append(str(entry.get("target_col") or "").strip())

    if columns and any(columns) and not all(columns):
        raise ValueError(
            "部分字段未选择「目标列」，请补齐后再同步；或全部留空按顺序连续写入"
        )
    target_columns = ",".join(columns) if columns and all(columns) else ""
    return ",".join(parts), target_columns


FILTER_OPERATORS = [
    ("contains", "包含"),
    ("not_contains", "不包含"),
    ("equals", "等于"),
    ("not_equals", "不等于"),
    ("starts_with", "开头是"),
    ("ends_with", "结尾是"),
    ("is_empty", "为空"),
    ("not_empty", "不为空"),
]
FILTER_OPERATOR_KEYS = {key for key, _ in FILTER_OPERATORS}


def normalize_filter_rules(entries: object) -> list[dict]:
    result: list[dict] = []
    if not isinstance(entries, list):
        return result
    for item in entries:
        if not isinstance(item, dict):
            continue
        field_name = str(item.get("field") or "").strip()
        if not field_name:
            continue
        operator = str(item.get("operator") or "contains").strip()
        if operator not in FILTER_OPERATOR_KEYS:
            operator = "contains"
        result.append(
            {
                "field": field_name,
                "operator": operator,
                "value": str(item.get("value") or ""),
            }
        )
    return result


class MainWindow(QMainWindow):
    log_line = pyqtSignal(str)

    def __init__(self, profile_hint: str = "") -> None:
        super().__init__()
        self.app_config = default_app_config()
        self.current_profile = DEFAULT_PROFILE
        self._profile_hint = profile_hint
        self.sheets_cache: dict[str, list[str]] = {}
        self.sheet_names: dict[str, str] = {}
        self.target_columns: list[dict] = []
        self.target_column_names: dict[str, str] = {}
        self.worker: SyncWorker | None = None
        self.fetch_worker: FetchWorker | None = None
        self.target_worker: TargetColumnsWorker | None = None
        self.target_sheets_worker: TargetSheetsWorker | None = None
        self.export_worker: ExportWorker | None = None
        self._export_field_selection: set[str] | None = None
        self.scheduler: Scheduler | None = None
        self.profile_schedulers: dict[str, Scheduler] = {}
        self.sync_queue: list[tuple[str, sync.Config, str]] = []
        self._active_name: str | None = None
        self._scheduler_warnings: dict[str, str] = {}
        self._scheduler_names: list[str] = []
        self._loading_config = False
        self.tray: QSystemTrayIcon | None = None
        self._allow_quit = False
        self._tray_tip_shown = False
        self._current_dark = resolve_dark(
            str(QSettings().value("theme", THEME_AUTO) or THEME_AUTO)
        )

        self.setWindowTitle(APP_NAME)
        self.setWindowIcon(make_app_icon())
        self.resize(940, 760)

        self.log_line.connect(self._append_log)
        handler = QtLogHandler(self.log_line.emit)
        handler.setFormatter(
            logging.Formatter("%(asctime)s  %(levelname)s  %(message)s", "%H:%M:%S")
        )
        logging.getLogger().setLevel(logging.INFO)
        logging.getLogger("urllib3").setLevel(logging.WARNING)
        logging.getLogger().addHandler(handler)

        self._build_ui()
        self._setup_profiles()
        self._apply_config(self.app_config)
        self._apply_scheduler()
        self._setup_tray()

        self.timer = QTimer(self)
        self.timer.setInterval(15000)
        self.timer.timeout.connect(self._on_tick)
        self.timer.start()

        self.statusBar().showMessage("就绪")

    # ---------------- 界面搭建 ----------------

    def _build_ui(self) -> None:
        central = QWidget()
        layout = QVBoxLayout(central)

        profile_row = QHBoxLayout()
        profile_row.addWidget(QLabel("配置文件"))
        self.profile_combo = QComboBox()
        self.profile_combo.setMinimumWidth(180)
        self.profile_combo.currentIndexChanged.connect(self._on_profile_changed)
        profile_row.addWidget(self.profile_combo)
        self.btn_save_as = QPushButton("另存为…")
        self.btn_save_as.clicked.connect(self._save_profile_as)
        self.btn_delete_profile = QPushButton("删除配置")
        self.btn_delete_profile.clicked.connect(self._delete_profile)
        profile_row.addWidget(self.btn_save_as)
        profile_row.addWidget(self.btn_delete_profile)
        profile_row.addStretch()

        profile_row.addWidget(QLabel("外观"))
        self.theme_combo = QComboBox()
        self.theme_combo.addItem("跟随系统", THEME_AUTO)
        self.theme_combo.addItem("浅色", THEME_LIGHT)
        self.theme_combo.addItem("深色", THEME_DARK)
        mode = str(QSettings().value("theme", THEME_AUTO) or THEME_AUTO)
        index = self.theme_combo.findData(mode)
        self.theme_combo.setCurrentIndex(index if index >= 0 else 0)
        self.theme_combo.currentIndexChanged.connect(self._on_theme_changed)
        profile_row.addWidget(self.theme_combo)
        layout.addLayout(profile_row)

        tabs = QTabWidget()
        tabs.addTab(self._build_connection_tab(), "连接配置")
        tabs.addTab(self._build_mapping_tab(), "列映射")
        tabs.addTab(self._build_export_tab(), "导出本地")
        tabs.addTab(self._build_filter_tab(), "筛选")
        tabs.addTab(self._build_content_tab(), "内容处理")
        tabs.addTab(self._build_schedule_tab(), "定时任务")
        layout.addWidget(tabs, 3)

        layout.addWidget(self._build_log_group(), 2)
        self.setCentralWidget(central)

    def _build_connection_tab(self) -> QWidget:
        page = QWidget()
        outer = QVBoxLayout(page)

        source_box = QGroupBox("数据源：WPS 多维表格")
        source_form = QFormLayout(source_box)
        self.src_webhook = QLineEdit()
        self.src_webhook.setPlaceholderText("粘贴源表 AirScript 的 Webhook 链接")
        self.src_token = QLineEdit()
        self.src_token.setEchoMode(QLineEdit.EchoMode.Password)
        self.src_token.setPlaceholderText("AirScript 脚本令牌")

        self.sheet_combo = QComboBox()
        self.sheet_combo.setEditable(True)
        self.sheet_combo.lineEdit().setPlaceholderText("点击右侧按钮读取，或直接填写 SheetId")
        self.sheet_combo.currentIndexChanged.connect(self._on_sheet_changed)
        self.btn_read = QPushButton("读取数据表与字段")
        self.btn_read.clicked.connect(self._read_sheets)
        sheet_row = QWidget()
        sheet_layout = QHBoxLayout(sheet_row)
        sheet_layout.setContentsMargins(0, 0, 0, 0)
        sheet_layout.addWidget(self.sheet_combo, 1)
        sheet_layout.addWidget(self.btn_read)

        self.src_view = QLineEdit()
        self.src_view.setPlaceholderText("可选，只同步某个视图")
        self.src_page_size = QSpinBox()
        self.src_page_size.setRange(50, 1000)
        self.src_page_size.setSingleStep(50)

        source_form.addRow("Webhook 链接", self.src_webhook)
        source_form.addRow("脚本令牌", self.src_token)
        source_form.addRow("数据表", sheet_row)
        source_form.addRow("视图 ID", self.src_view)
        source_form.addRow("每页读取条数", self.src_page_size)

        target_box = QGroupBox("目标：WPS 智能表格（AirScript 2.0）")
        target_form = QFormLayout(target_box)
        self.dst_webhook = QLineEdit()
        self.dst_webhook.setPlaceholderText("粘贴目标智能表格 AirScript 的 Webhook 链接")
        self.dst_token = QLineEdit()
        self.dst_token.setEchoMode(QLineEdit.EchoMode.Password)
        self.dst_token.setPlaceholderText("AirScript 脚本令牌")
        self.dst_sheet = QComboBox()
        self.dst_sheet.setEditable(True)
        self.dst_sheet.setInsertPolicy(QComboBox.InsertPolicy.NoInsert)
        if self.dst_sheet.lineEdit():
            self.dst_sheet.lineEdit().setPlaceholderText(
                "选择或输入工作表名称，留空=当前活动工作表"
            )
        self.btn_read_target_sheets = QPushButton("读取工作表")
        self.btn_read_target_sheets.clicked.connect(self._read_target_sheets)
        self.btn_read_target = QPushButton("读取目标表头")
        self.btn_read_target.clicked.connect(self._read_target_columns)
        target_sheet_row = QWidget()
        target_sheet_layout = QHBoxLayout(target_sheet_row)
        target_sheet_layout.setContentsMargins(0, 0, 0, 0)
        target_sheet_layout.addWidget(self.dst_sheet, 1)
        target_sheet_layout.addWidget(self.btn_read_target_sheets)
        self.dst_start_cell = QLineEdit()
        self.dst_start_cell.setPlaceholderText("A1")
        self.dst_clear = QCheckBox("写入前清空旧数据")
        self.dst_chunk_rows = QSpinBox()
        self.dst_chunk_rows.setRange(10, 5000)
        self.dst_chunk_rows.setSingleStep(100)
        self.dst_chunk_rows.setToolTip(
            "每次请求写入的行数，建议 500~2000；过大可能触发接口超时"
        )
        self.dst_fill_columns = QLineEdit()
        self.dst_fill_columns.setPlaceholderText(
            "如 F 或 F,G；留空则不填充（公式列不参与数据写入）"
        )
        self.dst_attachment_mode = QComboBox()
        self.dst_attachment_mode.addItem("写入文件名/链接（默认）", "text")
        self.dst_attachment_mode.addItem("图片插入目标单元格（仅 AirScript 1.0）", "image")
        self.dst_attachment_mode.setToolTip(
            "图片插入模式会先把图片下载并转成 base64，再写入目标单元格；"
            "AirScript 2.0 目前不支持 Range.InsertImage，只有 1.0 目标脚本可用；"
            "需要目标表粘贴最新版 target_write.js，图片较大时可能超时"
        )

        target_form.addRow("Webhook 链接", self.dst_webhook)
        target_form.addRow("脚本令牌", self.dst_token)
        target_form.addRow("工作表名称", target_sheet_row)
        target_form.addRow("目标表头", self.btn_read_target)
        target_form.addRow("起始单元格", self.dst_start_cell)
        target_form.addRow("", self.dst_clear)
        target_form.addRow("每批写入行数", self.dst_chunk_rows)
        target_form.addRow("公式填充列", self.dst_fill_columns)
        target_form.addRow("附件处理", self.dst_attachment_mode)

        outer.addWidget(source_box)
        outer.addWidget(target_box)
        outer.addStretch()
        return page

    def _build_mapping_tab(self) -> QWidget:
        page = QWidget()
        outer = QVBoxLayout(page)

        hint = QLabel(
            "勾选需要写入的字段；「目标列」可先点「读取目标表头」，同名会自动匹配，"
            "也可下拉选择或手动输入列字母（如 B）。全部留空则从起始单元格按顺序连续写入。"
        )
        hint.setWordWrap(True)
        hint.setStyleSheet("color: #5b6474;")
        outer.addWidget(hint)

        self.mapping_table = QTableWidget(0, 3)
        self.mapping_table.setHorizontalHeaderLabels(["启用", "源字段", "目标列"])
        self.mapping_table.verticalHeader().setVisible(False)
        self.mapping_table.setSelectionBehavior(
            QAbstractItemView.SelectionBehavior.SelectRows
        )
        self.mapping_table.setEditTriggers(
            QAbstractItemView.EditTrigger.DoubleClicked
            | QAbstractItemView.EditTrigger.SelectedClicked
            | QAbstractItemView.EditTrigger.EditKeyPressed
        )
        header = self.mapping_table.horizontalHeader()
        header.setSectionResizeMode(0, QHeaderView.ResizeMode.ResizeToContents)
        header.setSectionResizeMode(1, QHeaderView.ResizeMode.Stretch)
        header.setSectionResizeMode(2, QHeaderView.ResizeMode.Stretch)
        outer.addWidget(self.mapping_table, 1)

        buttons = QHBoxLayout()
        self.btn_add_field = QPushButton("添加一行")
        self.btn_add_field.clicked.connect(self._add_mapping_row)
        self.btn_del_field = QPushButton("删除选中")
        self.btn_del_field.clicked.connect(self._remove_mapping_rows)
        self.btn_up_field = QPushButton("上移")
        self.btn_up_field.clicked.connect(lambda: self._move_mapping_row(-1))
        self.btn_down_field = QPushButton("下移")
        self.btn_down_field.clicked.connect(lambda: self._move_mapping_row(1))
        self.header_check = QCheckBox("写入表头")

        buttons.addWidget(self.btn_add_field)
        buttons.addWidget(self.btn_del_field)
        buttons.addWidget(self.btn_up_field)
        buttons.addWidget(self.btn_down_field)
        buttons.addStretch()
        buttons.addWidget(self.header_check)
        outer.addLayout(buttons)
        return page

    def _build_export_tab(self) -> QWidget:
        page = QWidget()
        outer = QVBoxLayout(page)

        hint = QLabel(
            "把当前数据表的记录导出为本地 CSV（Excel 可直接打开），"
            "并可把图片/附件下载到 CSV 同级的附件文件夹。"
            "字段来自「读取数据表与字段」的结果。"
        )
        hint.setWordWrap(True)
        hint.setStyleSheet("color: #5b6474;")
        outer.addWidget(hint)

        dir_row = QHBoxLayout()
        dir_row.addWidget(QLabel("导出目录"))
        self.export_dir = QLineEdit()
        self.export_dir.setPlaceholderText("选择保存导出文件和附件的文件夹")
        dir_row.addWidget(self.export_dir, 1)
        self.btn_choose_export_dir = QPushButton("选择目录")
        self.btn_choose_export_dir.clicked.connect(self._choose_export_dir)
        dir_row.addWidget(self.btn_choose_export_dir)
        outer.addLayout(dir_row)

        options = QHBoxLayout()
        options.addWidget(QLabel("格式"))
        self.export_format = QComboBox()
        self.export_format.addItem("CSV + 附件文件夹", "csv")
        self.export_format.addItem("Excel（图片嵌入单元格）", "xlsx")
        self.export_format.setToolTip(
            "Excel 模式会把 png/jpg 图片嵌入单元格，其他附件保留为文件链接"
        )
        options.addWidget(self.export_format)
        options.addSpacing(12)
        self.export_download = QCheckBox("下载图片/附件到本地")
        self.export_download.setChecked(True)
        self.export_include_id = QCheckBox("包含记录ID列")
        self.export_include_id.setChecked(True)
        self.export_apply_filter = QCheckBox("应用「筛选」页条件")
        self.export_apply_filter.setChecked(True)
        options.addWidget(self.export_download)
        options.addSpacing(12)
        options.addWidget(QLabel("附件并发"))
        self.export_threads = QSpinBox()
        self.export_threads.setRange(1, 32)
        self.export_threads.setValue(3)
        self.export_threads.setToolTip(
            "同时下载的附件数量；过大可能触发 WPS 限流，建议 3~8"
        )
        options.addWidget(self.export_threads)
        options.addSpacing(12)
        options.addWidget(QLabel("附件上限"))
        self.export_max_attachments = QSpinBox()
        self.export_max_attachments.setRange(0, 100000)
        self.export_max_attachments.setValue(2000)
        self.export_max_attachments.setSpecialValueText("不限")
        self.export_max_attachments.setToolTip(
            "超过这个数量时只写入链接/文件名，不下载附件；0 表示不限。"
            "37,000 个附件逐个下载并嵌入 Excel 会非常慢，建议分批导出"
        )
        options.addWidget(self.export_max_attachments)
        options.addSpacing(12)
        options.addWidget(self.export_include_id)
        options.addWidget(self.export_apply_filter)
        options.addStretch()
        outer.addLayout(options)

        self.export_table = QTableWidget(0, 2)
        self.export_table.setHorizontalHeaderLabels(["导出", "字段"])
        self.export_table.verticalHeader().setVisible(False)
        self.export_table.setSelectionBehavior(
            QAbstractItemView.SelectionBehavior.SelectRows
        )
        header = self.export_table.horizontalHeader()
        header.setSectionResizeMode(0, QHeaderView.ResizeMode.ResizeToContents)
        header.setSectionResizeMode(1, QHeaderView.ResizeMode.Stretch)
        outer.addWidget(self.export_table, 1)

        buttons = QHBoxLayout()
        self.btn_export_all = QPushButton("全选")
        self.btn_export_all.clicked.connect(
            lambda: self._set_all_export_fields(True)
        )
        self.btn_export_none = QPushButton("全不选")
        self.btn_export_none.clicked.connect(
            lambda: self._set_all_export_fields(False)
        )
        buttons.addWidget(self.btn_export_all)
        buttons.addWidget(self.btn_export_none)
        buttons.addStretch()
        self.btn_export = QPushButton("导出到本地")
        self.btn_export.setObjectName("primary")
        self.btn_export.clicked.connect(self._start_export)
        buttons.addWidget(self.btn_export)
        self.btn_stop_export = QPushButton("停止")
        self.btn_stop_export.setEnabled(False)
        self.btn_stop_export.clicked.connect(self._stop_export)
        buttons.addWidget(self.btn_stop_export)
        outer.addLayout(buttons)
        return page

    def _refresh_export_fields(self, preserve: bool = True) -> None:
        if preserve and self.export_table.rowCount():
            self._export_field_selection = set(self._export_fields())
        self.export_table.setRowCount(0)
        for field in self._filter_fields():
            row = self.export_table.rowCount()
            self.export_table.insertRow(row)
            check = QTableWidgetItem()
            check.setFlags(
                Qt.ItemFlag.ItemIsUserCheckable | Qt.ItemFlag.ItemIsEnabled
            )
            checked = (
                True
                if self._export_field_selection is None
                else field in self._export_field_selection
            )
            check.setCheckState(
                Qt.CheckState.Checked if checked else Qt.CheckState.Unchecked
            )
            self.export_table.setItem(row, 0, check)
            name_item = QTableWidgetItem(field)
            name_item.setFlags(
                Qt.ItemFlag.ItemIsEnabled | Qt.ItemFlag.ItemIsSelectable
            )
            self.export_table.setItem(row, 1, name_item)

    def _set_export_fields(self, names: list[str]) -> None:
        selected = {str(name) for name in names if str(name).strip()}
        self._export_field_selection = selected or None
        self._refresh_export_fields(preserve=False)

    def _export_fields(self) -> list[str]:
        fields: list[str] = []
        for row in range(self.export_table.rowCount()):
            check = self.export_table.item(row, 0)
            name_item = self.export_table.item(row, 1)
            if (
                check is not None
                and name_item is not None
                and check.checkState() == Qt.CheckState.Checked
            ):
                fields.append(name_item.text())
        return fields

    def _set_all_export_fields(self, checked: bool) -> None:
        state = Qt.CheckState.Checked if checked else Qt.CheckState.Unchecked
        for row in range(self.export_table.rowCount()):
            item = self.export_table.item(row, 0)
            if item is not None:
                item.setCheckState(state)

    def _choose_export_dir(self) -> None:
        start = self.export_dir.text().strip() or str(Path.home())
        path = QFileDialog.getExistingDirectory(self, "选择导出目录", start)
        if path:
            self.export_dir.setText(path)

    def _start_export(self) -> None:
        if self.export_worker is not None and self.export_worker.isRunning():
            self.statusBar().showMessage("导出任务正在运行，请稍后", 5000)
            return
        if self._active_name or (self.worker is not None and self.worker.isRunning()):
            logging.warning("同步任务正在运行，暂时不能导出")
            self.statusBar().showMessage("同步任务正在运行，请稍后再导出", 5000)
            return

        webhook = self.src_webhook.text().strip()
        token = self.src_token.text().strip()
        sheet_id = self._current_sheet_id()
        missing = []
        if not webhook:
            missing.append("源表 Webhook 链接")
        if not token:
            missing.append("源表脚本令牌")
        if not sheet_id:
            missing.append("源数据表")
        if missing:
            QMessageBox.warning(
                self, "配置不完整", "请先填写：" + "、".join(missing)
            )
            return

        fields = self._export_fields()
        if not fields:
            QMessageBox.warning(self, "没有字段", "请至少勾选一个要导出的字段")
            return

        directory = self.export_dir.text().strip()
        if not directory:
            QMessageBox.warning(self, "没有目录", "请先选择导出目录")
            return
        out_dir = Path(directory).expanduser()
        try:
            out_dir.mkdir(parents=True, exist_ok=True)
        except OSError as exc:
            QMessageBox.warning(self, "目录不可用", f"无法创建目录：{exc}")
            return

        filter_rules = (
            self._filter_rules()
            if self.export_apply_filter.isChecked() and self.filter_enable.isChecked()
            else []
        )
        sheet_name = self.sheet_names.get(sheet_id, "")
        file_stem = f"多维表格导出_{datetime.now():%Y%m%d_%H%M%S}"
        if sheet_name:
            file_stem += f"_{sheet_name}"

        self._save_config(silent=True)
        self.btn_export.setEnabled(False)
        self.btn_export.setText("导出中…")
        self.btn_stop_export.setEnabled(True)
        self.statusBar().showMessage("正在读取源数据并导出…")
        logging.info(
            "开始导出：数据表「%s」，字段 %d 个，目录 %s",
            sheet_name or sheet_id,
            len(fields),
            out_dir,
        )
        worker = ExportWorker(
            webhook,
            token,
            sheet_id,
            self.src_view.text().strip(),
            self.src_page_size.value(),
            fields,
            str(out_dir),
            file_stem,
            str(self.export_format.currentData() or "csv"),
            self.export_download.isChecked(),
            self.export_threads.value(),
            self.export_max_attachments.value(),
            self.export_include_id.isChecked(),
            filter_rules,
            str(self.filter_match.currentData() or "all"),
            self,
        )
        worker.finished.connect(self._on_export_finished)
        self.export_worker = worker
        worker.start()

    def _on_export_finished(self) -> None:
        worker = self.export_worker
        if worker is None:
            return
        ok = bool(worker.ok)
        message = worker.message or ("导出完成" if ok else "导出失败")
        if ok:
            logging.info("导出完成：%s", message)
            self.statusBar().showMessage(message, 8000)
            QMessageBox.information(
                self,
                "导出完成",
                f"{message}\n\n文件：{worker.file_path}",
            )
        elif message == "已停止导出":
            logging.warning("导出已停止")
            self.statusBar().showMessage("导出已停止", 5000)
        else:
            logging.error("导出失败：%s", message)
            self.statusBar().showMessage(f"导出失败：{message}", 8000)
            QMessageBox.warning(self, "导出失败", message)
        self.export_worker = None
        worker.deleteLater()
        self.btn_export.setEnabled(True)
        self.btn_export.setText("导出到本地")
        self.btn_stop_export.setEnabled(False)
        self._pump_sync_queue()

    def _stop_export(self) -> None:
        worker = self.export_worker
        if worker is None:
            return
        logging.warning("正在停止导出…")
        self.statusBar().showMessage("正在停止导出…")
        self.btn_stop_export.setEnabled(False)
        worker.stop()

    def _build_filter_tab(self) -> QWidget:
        page = QWidget()
        outer = QVBoxLayout(page)

        hint = QLabel(
            "在写入前筛选源数据，只影响目标表内容，不会修改源表。"
            "字段来自「读取数据表与字段」的结果；为空/不为空时忽略值。"
        )
        hint.setWordWrap(True)
        hint.setStyleSheet("color: #5b6474;")
        outer.addWidget(hint)

        top = QHBoxLayout()
        self.filter_enable = QCheckBox("启用源数据筛选（独立开关，随配置保存）")
        self.filter_enable.toggled.connect(self._update_filter_state)
        top.addWidget(self.filter_enable)
        top.addSpacing(16)
        top.addWidget(QLabel("条件组合"))
        self.filter_match = QComboBox()
        self.filter_match.addItem("满足全部条件（AND）", "all")
        self.filter_match.addItem("满足任一条件（OR）", "any")
        top.addWidget(self.filter_match)
        top.addStretch()
        outer.addLayout(top)

        self.filter_table = QTableWidget(0, 3)
        self.filter_table.setHorizontalHeaderLabels(["字段", "条件", "值"])
        self.filter_table.verticalHeader().setVisible(False)
        self.filter_table.setSelectionBehavior(
            QAbstractItemView.SelectionBehavior.SelectRows
        )
        header = self.filter_table.horizontalHeader()
        header.setSectionResizeMode(0, QHeaderView.ResizeMode.Stretch)
        header.setSectionResizeMode(1, QHeaderView.ResizeMode.ResizeToContents)
        header.setSectionResizeMode(2, QHeaderView.ResizeMode.Stretch)
        outer.addWidget(self.filter_table, 1)

        buttons = QHBoxLayout()
        self.btn_add_filter = QPushButton("添加条件")
        self.btn_add_filter.clicked.connect(lambda: self._add_filter_row())
        self.btn_del_filter = QPushButton("删除选中")
        self.btn_del_filter.clicked.connect(self._remove_filter_rows)
        buttons.addWidget(self.btn_add_filter)
        buttons.addWidget(self.btn_del_filter)
        buttons.addStretch()
        outer.addLayout(buttons)
        self._update_filter_state(False)
        return page

    def _filter_fields(self) -> list[str]:
        return list(self.sheets_cache.get(self._current_sheet_id(), []))

    def _add_filter_row(self, rule: dict | None = None) -> None:
        rule = rule or {}
        row = self.filter_table.rowCount()
        self.filter_table.insertRow(row)

        field_combo = QComboBox()
        field_combo.setEditable(True)
        field_combo.setInsertPolicy(QComboBox.InsertPolicy.NoInsert)
        if field_combo.lineEdit():
            field_combo.lineEdit().setPlaceholderText("选择或输入源字段")
        field_combo.addItems(self._filter_fields())
        field_combo.setCurrentText(str(rule.get("field") or ""))
        self.filter_table.setCellWidget(row, 0, field_combo)

        operator_combo = QComboBox()
        for key, label in FILTER_OPERATORS:
            operator_combo.addItem(label, key)
        index = operator_combo.findData(str(rule.get("operator") or "contains"))
        operator_combo.setCurrentIndex(index if index >= 0 else 0)
        self.filter_table.setCellWidget(row, 1, operator_combo)

        self.filter_table.setItem(
            row, 2, QTableWidgetItem(str(rule.get("value") or ""))
        )

    def _remove_filter_rows(self) -> None:
        rows = sorted(
            {index.row() for index in self.filter_table.selectedIndexes()},
            reverse=True,
        )
        if not rows and self.filter_table.currentRow() >= 0:
            rows = [self.filter_table.currentRow()]
        for row in rows:
            self.filter_table.removeRow(row)

    def _filter_rules(self) -> list[dict]:
        rules: list[dict] = []
        for row in range(self.filter_table.rowCount()):
            field_combo = self.filter_table.cellWidget(row, 0)
            operator_combo = self.filter_table.cellWidget(row, 1)
            field_name = (
                field_combo.currentText().strip()
                if isinstance(field_combo, QComboBox)
                else ""
            )
            if not field_name:
                continue
            operator = (
                str(operator_combo.currentData() or "contains")
                if isinstance(operator_combo, QComboBox)
                else "contains"
            )
            item = self.filter_table.item(row, 2)
            rules.append(
                {
                    "field": field_name,
                    "operator": operator,
                    "value": item.text().strip() if item else "",
                }
            )
        return rules

    def _set_filter_rules(self, rules: list[dict]) -> None:
        self.filter_table.setRowCount(0)
        for rule in rules:
            if isinstance(rule, dict):
                self._add_filter_row(rule)

    def _refresh_filter_fields(self) -> None:
        fields = self._filter_fields()
        if not fields:
            return
        for row in range(self.filter_table.rowCount()):
            combo = self.filter_table.cellWidget(row, 0)
            if not isinstance(combo, QComboBox):
                continue
            current = combo.currentText().strip()
            combo.blockSignals(True)
            combo.clear()
            combo.addItems(fields)
            combo.setCurrentText(current)
            combo.blockSignals(False)

    def _update_filter_state(self, enabled: bool | None = None) -> None:
        if enabled is None:
            enabled = self.filter_enable.isChecked()
        self.filter_table.setEnabled(enabled)
        self.filter_match.setEnabled(enabled)
        self.btn_add_filter.setEnabled(enabled)
        self.btn_del_filter.setEnabled(enabled)

    def _build_content_tab(self) -> QWidget:
        page = QWidget()
        outer = QVBoxLayout(page)

        hint = QLabel(
            "只处理写入目标表的内容，源表不会被修改。每行一条规则，"
            "「源字段」留空表示全部字段；同一字段的多条规则按表格顺序依次执行。"
            "处理顺序：删除字符 → 删除开头 → 删除结尾 → 添加前后缀。"
        )
        hint.setWordWrap(True)
        hint.setStyleSheet("color: #5b6474;")
        outer.addWidget(hint)

        self.sanitize_enable = QCheckBox("启用写入前内容处理（独立开关，随配置保存）")
        self.sanitize_enable.toggled.connect(self._update_sanitize_state)
        outer.addWidget(self.sanitize_enable)

        self.sanitize_table = QTableWidget(0, 6)
        self.sanitize_table.setHorizontalHeaderLabels(
            ["源字段", "删除字符", "删开头", "删结尾", "添加前缀", "添加后缀"]
        )
        self.sanitize_table.verticalHeader().setVisible(False)
        self.sanitize_table.setSelectionBehavior(
            QAbstractItemView.SelectionBehavior.SelectRows
        )
        header = self.sanitize_table.horizontalHeader()
        header.setSectionResizeMode(0, QHeaderView.ResizeMode.Stretch)
        header.setSectionResizeMode(1, QHeaderView.ResizeMode.Stretch)
        header.setSectionResizeMode(2, QHeaderView.ResizeMode.ResizeToContents)
        header.setSectionResizeMode(3, QHeaderView.ResizeMode.ResizeToContents)
        header.setSectionResizeMode(4, QHeaderView.ResizeMode.Stretch)
        header.setSectionResizeMode(5, QHeaderView.ResizeMode.Stretch)
        outer.addWidget(self.sanitize_table, 1)

        buttons = QHBoxLayout()
        self.btn_add_sanitize = QPushButton("添加规则")
        self.btn_add_sanitize.clicked.connect(lambda: self._add_sanitize_rule())
        self.btn_del_sanitize = QPushButton("删除选中")
        self.btn_del_sanitize.clicked.connect(self._remove_sanitize_rules)
        buttons.addWidget(self.btn_add_sanitize)
        buttons.addWidget(self.btn_del_sanitize)
        buttons.addStretch()
        outer.addLayout(buttons)
        self._update_sanitize_state(False)
        return page

    def _add_sanitize_rule(self, rule: dict | None = None) -> None:
        rule = rule or {}
        row = self.sanitize_table.rowCount()
        self.sanitize_table.insertRow(row)
        self.sanitize_table.setItem(
            row, 0, QTableWidgetItem(str(rule.get("source") or ""))
        )
        self.sanitize_table.setItem(
            row, 1, QTableWidgetItem(str(rule.get("chars") or ""))
        )
        for column, key in ((2, "trim_start"), (3, "trim_end")):
            spin = QSpinBox()
            spin.setRange(0, 1000)
            spin.setValue(int(rule.get(key) or 0))
            self.sanitize_table.setCellWidget(row, column, spin)
        self.sanitize_table.setItem(
            row, 4, QTableWidgetItem(str(rule.get("prefix") or ""))
        )
        self.sanitize_table.setItem(
            row, 5, QTableWidgetItem(str(rule.get("suffix") or ""))
        )

    def _remove_sanitize_rules(self) -> None:
        rows = sorted(
            {index.row() for index in self.sanitize_table.selectedIndexes()},
            reverse=True,
        )
        for row in rows:
            self.sanitize_table.removeRow(row)

    def _sanitize_rules(self) -> list[dict]:
        rules: list[dict] = []
        for row in range(self.sanitize_table.rowCount()):
            texts = []
            for column in (0, 1, 4, 5):
                item = self.sanitize_table.item(row, column)
                texts.append(item.text().strip() if item else "")
            spins = []
            for column in (2, 3):
                widget = self.sanitize_table.cellWidget(row, column)
                spins.append(widget.value() if isinstance(widget, QSpinBox) else 0)
            source, chars, prefix, suffix = texts
            trim_start, trim_end = spins
            if not any((source, chars, trim_start, trim_end, prefix, suffix)):
                continue
            rules.append(
                {
                    "source": source,
                    "chars": chars,
                    "trim_start": trim_start,
                    "trim_end": trim_end,
                    "prefix": prefix,
                    "suffix": suffix,
                }
            )
        return rules

    def _set_sanitize_rules(self, rules: list[dict]) -> None:
        self.sanitize_table.setRowCount(0)
        for rule in rules:
            if isinstance(rule, dict):
                self._add_sanitize_rule(rule)

    @staticmethod
    def _config_sanitize_rules(target: dict) -> list[dict]:
        rules = target.get("sanitize_rules")
        if isinstance(rules, list) and rules:
            return [rule for rule in rules if isinstance(rule, dict)]

        # 兼容 v1.0.3 的单一规则配置
        chars = str(target.get("sanitize_chars") or "")
        try:
            trim_start = int(target.get("sanitize_trim_start") or 0)
        except (TypeError, ValueError):
            trim_start = 0
        try:
            trim_end = int(target.get("sanitize_trim_end") or 0)
        except (TypeError, ValueError):
            trim_end = 0
        prefix = str(target.get("sanitize_prefix") or "")
        suffix = str(target.get("sanitize_suffix") or "")
        if not any((chars, trim_start, trim_end, prefix, suffix)):
            return []
        columns = [
            part.strip()
            for part in str(target.get("sanitize_columns") or "").split(",")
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

    def _build_schedule_tab(self) -> QWidget:
        page = QWidget()
        outer = QVBoxLayout(page)

        self.schedule_enable = QCheckBox(
            "启用此配置的后台定时同步（可同时启用多个配置）"
        )
        outer.addWidget(self.schedule_enable)
        schedule_hint = QLabel(
            "每个配置独立保存开关和定时规则；多个配置同时到点时按顺序排队执行，"
            "不会并发写入。"
        )
        schedule_hint.setWordWrap(True)
        schedule_hint.setStyleSheet("color: #5b6474;")
        outer.addWidget(schedule_hint)

        weekday_box = QGroupBox("执行日期")
        weekday_layout = QHBoxLayout(weekday_box)
        self.weekday_boxes: list[QCheckBox] = []
        for name in WEEKDAY_NAMES:
            box = QCheckBox(name)
            box.setChecked(True)
            weekday_layout.addWidget(box)
            self.weekday_boxes.append(box)
        weekday_layout.addStretch()
        outer.addWidget(weekday_box)

        time_box = QGroupBox("指定时间点（可添加多个）")
        time_layout = QVBoxLayout(time_box)
        add_row = QHBoxLayout()
        self.time_edit = QTimeEdit(QTime(9, 0))
        self.time_edit.setDisplayFormat("HH:mm")
        self.btn_add_time = QPushButton("添加时间")
        self.btn_add_time.clicked.connect(self._add_time_point)
        add_row.addWidget(QLabel("时间"))
        add_row.addWidget(self.time_edit)
        add_row.addWidget(self.btn_add_time)
        add_row.addStretch()
        time_layout.addLayout(add_row)

        self.time_list = QListWidget()
        self.time_list.setMaximumHeight(120)
        time_layout.addWidget(self.time_list)

        remove_row = QHBoxLayout()
        self.btn_del_time = QPushButton("删除选中时间")
        self.btn_del_time.clicked.connect(self._remove_time_point)
        remove_row.addWidget(self.btn_del_time)
        remove_row.addStretch()
        time_layout.addLayout(remove_row)
        outer.addWidget(time_box)

        interval_box = QGroupBox("运行时间段与间隔")
        interval_grid = QGridLayout(interval_box)
        self.interval_enable = QCheckBox("在时间段内按间隔触发")
        interval_grid.addWidget(self.interval_enable, 0, 0, 1, 4)
        self.interval_start = QTimeEdit(QTime(9, 0))
        self.interval_start.setDisplayFormat("HH:mm")
        self.interval_end = QTimeEdit(QTime(18, 0))
        self.interval_end.setDisplayFormat("HH:mm")
        self.interval_minutes = QSpinBox()
        self.interval_minutes.setRange(5, 720)
        self.interval_minutes.setSingleStep(5)
        self.interval_minutes.setValue(60)
        self.interval_minutes.setSuffix(" 分钟")
        interval_grid.addWidget(QLabel("从"), 1, 0)
        interval_grid.addWidget(self.interval_start, 1, 1)
        interval_grid.addWidget(QLabel("到"), 1, 2)
        interval_grid.addWidget(self.interval_end, 1, 3)
        interval_grid.addWidget(QLabel("每"), 2, 0)
        interval_grid.addWidget(self.interval_minutes, 2, 1)
        interval_grid.addWidget(QLabel("触发一次"), 2, 2, 1, 2)
        outer.addWidget(interval_box)

        self.next_run_label = QLabel("下次执行：—")
        self.next_run_label.setStyleSheet(
            "color: #2f7cf6; font-weight: 600; padding: 6px 2px;"
        )
        outer.addWidget(self.next_run_label)

        note = QLabel(
            "说明：时间点与时间段互不影响，可同时启用；未勾选任何日期表示每天执行。"
            "到点后由软件自身发起同步，若上一次同步仍在进行则会跳过本次。"
        )
        note.setWordWrap(True)
        note.setStyleSheet("color: #5b6474;")
        outer.addWidget(note)
        outer.addStretch()

        # 调度相关控件变化时立即重建调度器
        self.schedule_enable.toggled.connect(self._apply_scheduler)
        self.interval_enable.toggled.connect(self._apply_scheduler)
        self.interval_start.timeChanged.connect(self._apply_scheduler)
        self.interval_end.timeChanged.connect(self._apply_scheduler)
        self.interval_minutes.valueChanged.connect(self._apply_scheduler)
        self.time_list.model().rowsInserted.connect(self._apply_scheduler)
        self.time_list.model().rowsRemoved.connect(self._apply_scheduler)
        for box in self.weekday_boxes:
            box.toggled.connect(self._apply_scheduler)

        return page

    def _build_log_group(self) -> QWidget:
        box = QGroupBox("运行日志")
        layout = QVBoxLayout(box)

        buttons = QHBoxLayout()
        self.btn_save = QPushButton("保存配置")
        self.btn_save.clicked.connect(lambda: self._save_config(silent=False))
        self.btn_sync = QPushButton("立即同步")
        self.btn_sync.setObjectName("primary")
        self.btn_sync.clicked.connect(lambda: self._start_sync(auto=False))
        self.btn_clear_log = QPushButton("清空日志")
        self.btn_clear_log.clicked.connect(self._clear_log)
        self.btn_stop_sync = QPushButton("停止")
        self.btn_stop_sync.setEnabled(False)
        self.btn_stop_sync.clicked.connect(self._stop_sync)

        buttons.addStretch()
        buttons.addWidget(self.btn_save)
        buttons.addWidget(self.btn_sync)
        buttons.addWidget(self.btn_stop_sync)
        buttons.addWidget(self.btn_clear_log)
        layout.addLayout(buttons)

        self.log_view = QPlainTextEdit()
        self.log_view.setReadOnly(True)
        self.log_view.setMaximumBlockCount(3000)
        self.log_view.setFont(QFont("Microsoft YaHei UI", 9))
        layout.addWidget(self.log_view, 1)
        return box

    # ---------------- 配置回填 / 收集 ----------------

    def _update_sanitize_state(self, enabled: bool | None = None) -> None:
        if enabled is None:
            enabled = self.sanitize_enable.isChecked()
        self.sanitize_table.setEnabled(enabled)
        self.btn_add_sanitize.setEnabled(enabled)
        self.btn_del_sanitize.setEnabled(enabled)

    def _apply_config(self, config: dict) -> None:
        self._loading_config = True
        # 切换配置时清空上一个配置的缓存
        self.sheets_cache = {}
        self.sheet_names = {}
        self.target_columns = []
        self.target_column_names = {}
        self.sheet_combo.blockSignals(True)
        self.sheet_combo.clear()
        self.sheet_combo.blockSignals(False)
        self.dst_sheet.blockSignals(True)
        self.dst_sheet.clear()
        self.dst_sheet.setCurrentIndex(-1)
        self.dst_sheet.setEditText("")
        self.dst_sheet.blockSignals(False)

        source = config.get("source") or {}
        self.src_webhook.setText(str(source.get("webhook") or ""))
        self.src_token.setText(str(source.get("token") or ""))
        self.src_view.setText(str(source.get("view_id") or ""))
        try:
            self.src_page_size.setValue(int(source.get("page_size") or 200))
        except (TypeError, ValueError):
            self.src_page_size.setValue(200)

        sheet_id = str(source.get("sheet_id") or "").strip()
        if sheet_id:
            sheet_name = str(source.get("sheet_name") or "").strip()
            self.sheet_names[sheet_id] = sheet_name
            display = (
                f"{sheet_name}（SheetId={sheet_id}）"
                if sheet_name
                else f"SheetId={sheet_id}"
            )
            self.sheet_combo.addItem(display, sheet_id)
            self.sheet_combo.setCurrentIndex(0)

        target = config.get("target") or {}
        self.dst_webhook.setText(str(target.get("webhook") or ""))
        self.dst_token.setText(str(target.get("token") or ""))
        self.dst_sheet.setCurrentText(str(target.get("sheet_name") or ""))
        self.dst_start_cell.setText(str(target.get("start_cell") or "A1"))
        self.dst_clear.setChecked(bool(target.get("clear", True)))
        try:
            self.dst_chunk_rows.setValue(int(target.get("chunk_rows") or 50))
        except (TypeError, ValueError):
            self.dst_chunk_rows.setValue(50)
        self.dst_fill_columns.setText(str(target.get("fill_columns") or ""))
        attachment_index = self.dst_attachment_mode.findData(
            str(target.get("attachment_mode") or "text")
        )
        self.dst_attachment_mode.setCurrentIndex(
            attachment_index if attachment_index >= 0 else 0
        )
        self.sanitize_enable.setChecked(bool(target.get("sanitize_enabled", False)))
        self._set_sanitize_rules(self._config_sanitize_rules(target))
        self._update_sanitize_state()

        self.header_check.setChecked(bool(config.get("include_header", True)))

        self.filter_enable.setChecked(bool(config.get("filter_enabled", False)))
        match_index = self.filter_match.findData(
            str(config.get("filter_match") or "all")
        )
        self.filter_match.setCurrentIndex(match_index if match_index >= 0 else 0)
        self._set_filter_rules(normalize_filter_rules(config.get("filters")))
        self._update_filter_state()

        export_config = config.get("export") or {}
        self.export_dir.setText(str(export_config.get("directory") or ""))
        format_index = self.export_format.findData(
            str(export_config.get("format") or "csv")
        )
        self.export_format.setCurrentIndex(format_index if format_index >= 0 else 0)
        self.export_download.setChecked(
            bool(export_config.get("download_attachments", True))
        )
        try:
            self.export_threads.setValue(
                max(1, min(32, int(export_config.get("download_threads") or 3)))
            )
        except (TypeError, ValueError):
            self.export_threads.setValue(3)
        try:
            self.export_max_attachments.setValue(
                max(0, min(100000, int(export_config.get("max_attachments", 2000))))
            )
        except (TypeError, ValueError):
            self.export_max_attachments.setValue(2000)
        self.export_include_id.setChecked(
            bool(export_config.get("include_record_id", True))
        )
        self.export_apply_filter.setChecked(
            bool(export_config.get("apply_filter", True))
        )
        self._set_export_fields(export_config.get("fields") or [])

        self._set_mapping_entries(normalize_mapping_entries(config.get("mapping")))

        schedule = ScheduleConfig.from_dict(config.get("schedule") or {})
        self.schedule_enable.setChecked(schedule.enabled)
        for index, box in enumerate(self.weekday_boxes):
            box.setChecked(index in schedule.weekdays)
        self.time_list.clear()
        for text in schedule.times:
            self.time_list.addItem(text)
        self.interval_enable.setChecked(schedule.interval_enabled)
        self._set_time_edit(self.interval_start, schedule.interval_start)
        self._set_time_edit(self.interval_end, schedule.interval_end)
        self.interval_minutes.setValue(schedule.interval_minutes)
        self._loading_config = False

    @staticmethod
    def _set_time_edit(widget: QTimeEdit, text: str) -> None:
        value = QTime.fromString(str(text or ""), "HH:mm")
        if value.isValid():
            widget.setTime(value)

    def _collect_form(self) -> dict:
        return {
            "source": {
                "webhook": self.src_webhook.text().strip(),
                "token": self.src_token.text().strip(),
                "sheet_id": self._current_sheet_id(),
                "sheet_name": self.sheet_names.get(self._current_sheet_id(), ""),
                "view_id": self.src_view.text().strip(),
                "page_size": self.src_page_size.value(),
            },
            "target": {
                "webhook": self.dst_webhook.text().strip(),
                "token": self.dst_token.text().strip(),
                "sheet_name": self.dst_sheet.currentText().strip(),
                "start_cell": self.dst_start_cell.text().strip() or "A1",
                "clear": self.dst_clear.isChecked(),
                "chunk_rows": self.dst_chunk_rows.value(),
                "fill_columns": self.dst_fill_columns.text().strip(),
                "attachment_mode": str(
                    self.dst_attachment_mode.currentData() or "text"
                ),
                "sanitize_enabled": self.sanitize_enable.isChecked(),
                "sanitize_rules": self._sanitize_rules(),
            },
            "include_header": self.header_check.isChecked(),
            "mapping": self._mapping_entries(),
            "filter_enabled": self.filter_enable.isChecked(),
            "filter_match": str(self.filter_match.currentData() or "all"),
            "filters": self._filter_rules(),
            "export": {
                "directory": self.export_dir.text().strip(),
                "format": str(self.export_format.currentData() or "csv"),
                "download_attachments": self.export_download.isChecked(),
                "download_threads": self.export_threads.value(),
                "max_attachments": self.export_max_attachments.value(),
                "include_record_id": self.export_include_id.isChecked(),
                "apply_filter": self.export_apply_filter.isChecked(),
                "fields": (
                    self._export_fields()
                    if self.export_table.rowCount()
                    else sorted(self._export_field_selection or [])
                ),
            },
            "schedule": self._collect_schedule().to_dict(),
        }

    def _collect_schedule(self) -> ScheduleConfig:
        times = [
            self.time_list.item(index).text().strip()
            for index in range(self.time_list.count())
        ]
        weekdays = [
            index for index, box in enumerate(self.weekday_boxes) if box.isChecked()
        ]
        return ScheduleConfig(
            enabled=self.schedule_enable.isChecked(),
            weekdays=weekdays,
            times=sorted({text for text in times if text}),
            interval_enabled=self.interval_enable.isChecked(),
            interval_start=self.interval_start.time().toString("HH:mm"),
            interval_end=self.interval_end.time().toString("HH:mm"),
            interval_minutes=self.interval_minutes.value(),
        )

    def _save_config(self, silent: bool) -> None:
        data = self._collect_form()
        path = profile_path(self.current_profile)
        try:
            if path != CONFIG_FILE:
                path.parent.mkdir(parents=True, exist_ok=True)
            path.write_text(
                json.dumps(data, ensure_ascii=False, indent=2),
                encoding="utf-8",
            )
        except OSError as exc:
            logging.error("保存配置失败：%s", exc)
            if not silent:
                QMessageBox.warning(self, "保存失败", f"无法写入 {path}：{exc}")
            return
        self.app_config = data
        if not self._loading_config:
            self._apply_scheduler()
        if not silent:
            self.statusBar().showMessage("配置已保存", 3000)
            logging.info("配置已保存到 %s", path)

    # ---------------- 列映射 ----------------

    def _current_sheet_id(self) -> str:
        data = self.sheet_combo.currentData()
        if data:
            return str(data)
        text = self.sheet_combo.currentText().strip()
        match = re.search(r"SheetId\s*=\s*(\d+)", text)
        if match:
            return match.group(1)
        return text

    def _on_sheet_changed(self, *args) -> None:
        if self.sheets_cache:
            self._refresh_mapping()
            self._refresh_filter_fields()
            self._export_field_selection = None
            self._refresh_export_fields(preserve=False)

    def _mapping_entries(self) -> list[dict]:
        entries: list[dict] = []
        for row in range(self.mapping_table.rowCount()):
            check_item = self.mapping_table.item(row, 0)
            source_item = self.mapping_table.item(row, 1)
            source = source_item.text().strip() if source_item else ""
            if not source:
                continue
            target_col, target_name = self._combo_column(
                self.mapping_table.cellWidget(row, 2)
            )
            entries.append(
                {
                    "enabled": bool(
                        check_item
                        and check_item.checkState() == Qt.CheckState.Checked
                    ),
                    "source": source,
                    "target_col": target_col,
                    "target_name": target_name,
                }
            )
        return entries

    def _make_target_combo(
        self, letter: str, name: str, source: str
    ) -> QComboBox:
        combo = QComboBox()
        combo.setEditable(True)
        if combo.lineEdit():
            combo.lineEdit().setPlaceholderText("选择或输入列字母")
        combo.addItem("（不写入）", "")

        for column in self.target_columns:
            column_name = str(column.get("name") or "").strip()
            display = (
                f"{column['letter']} · {column_name}"
                if column_name
                else column["letter"]
            )
            combo.addItem(display, column["letter"])

        wanted_letter = str(letter or "").strip().upper()
        if wanted_letter:
            index = combo.findData(wanted_letter)
            if index < 0:
                display = (
                    f"{wanted_letter} · {name}" if name else wanted_letter
                )
                combo.addItem(display, wanted_letter)
                index = combo.count() - 1
            combo.setCurrentIndex(index)
        else:
            # 读取目标表头后按同名自动匹配
            wanted_name = (name or source).strip()
            if wanted_name:
                matched = next(
                    (
                        column
                        for column in self.target_columns
                        if str(column.get("name") or "").strip() == wanted_name
                    ),
                    None,
                )
                if matched:
                    index = combo.findData(matched["letter"])
                    if index >= 0:
                        combo.setCurrentIndex(index)
                elif name:
                    combo.setEditText(name)
        return combo

    def _combo_column(self, combo) -> tuple[str, str]:
        if combo is None:
            return "", ""
        text = combo.currentText().strip()
        index = combo.currentIndex()
        if index >= 0 and text == combo.itemText(index):
            letter = str(combo.itemData(index) or "").strip().upper()
            if not letter:
                return "", ""
            name = self.target_column_names.get(letter, "")
            if not name and "·" in text:
                name = text.split("·", 1)[1].strip()
            return letter, name
        if not text or text == "（不写入）":
            return "", ""
        match = re.match(r"^([A-Za-z]{1,3})\s*(?:[·\-:：]\s*(.*))?$", text)
        if match:
            letter = match.group(1).strip().upper()
            name = (match.group(2) or "").strip() or self.target_column_names.get(
                letter, ""
            )
            return letter, name
        return "", text

    def _set_mapping_entries(self, entries: list[dict]) -> None:
        self.mapping_table.setRowCount(0)
        for entry in entries:
            row = self.mapping_table.rowCount()
            self.mapping_table.insertRow(row)
            self._fill_mapping_row(
                row,
                entry.get("enabled", True),
                entry.get("source", ""),
                entry.get("target_col", ""),
                entry.get("target_name", ""),
            )

    def _fill_mapping_row(
        self,
        row: int,
        enabled: bool,
        source: str,
        target_col: str = "",
        target_name: str = "",
    ) -> None:
        check_item = QTableWidgetItem()
        check_item.setFlags(
            Qt.ItemFlag.ItemIsEnabled
            | Qt.ItemFlag.ItemIsSelectable
            | Qt.ItemFlag.ItemIsUserCheckable
        )
        check_item.setCheckState(
            Qt.CheckState.Checked if enabled else Qt.CheckState.Unchecked
        )
        check_item.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
        self.mapping_table.setItem(row, 0, check_item)
        self.mapping_table.setItem(row, 1, QTableWidgetItem(str(source)))
        self.mapping_table.setCellWidget(
            row,
            2,
            self._make_target_combo(
                str(target_col or ""), str(target_name or ""), str(source or "")
            ),
        )

    def _add_mapping_row(self) -> None:
        row = self.mapping_table.rowCount()
        self.mapping_table.insertRow(row)
        self._fill_mapping_row(row, True, "", "", "")
        self.mapping_table.setCurrentCell(row, 1)
        self.mapping_table.editItem(self.mapping_table.item(row, 1))

    def _remove_mapping_rows(self) -> None:
        rows = sorted(
            {index.row() for index in self.mapping_table.selectedIndexes()},
            reverse=True,
        )
        if not rows and self.mapping_table.currentRow() >= 0:
            rows = [self.mapping_table.currentRow()]
        for row in rows:
            self.mapping_table.removeRow(row)

    def _move_mapping_row(self, delta: int) -> None:
        row = self.mapping_table.currentRow()
        if row < 0:
            rows = sorted({index.row() for index in self.mapping_table.selectedIndexes()})
            row = rows[0] if rows else -1
        if row < 0:
            return
        entries = self._mapping_entries()
        target = row + delta
        if not 0 <= target < len(entries):
            return
        entries[row], entries[target] = entries[target], entries[row]
        self._set_mapping_entries(entries)
        self.mapping_table.setCurrentCell(target, 1)

    def _refresh_mapping(self, force: bool = False) -> None:
        fields = self.sheets_cache.get(self._current_sheet_id(), [])
        if not fields:
            return
        existing = {entry["source"]: entry for entry in self._mapping_entries()}
        current_sources = [entry["source"] for entry in self._mapping_entries()]
        if not force and set(current_sources) == set(fields):
            return

        entries: list[dict] = []
        for name in fields:
            old = existing.get(name)
            entries.append(
                {
                    "enabled": old["enabled"] if old else True,
                    "source": name,
                    "target_col": old["target_col"] if old else "",
                    "target_name": (
                        old["target_name"] if old and old["target_name"] else name
                    ),
                }
            )
        self._set_mapping_entries(entries)
        logging.info("字段：%s", "、".join(fields))

    # ---------------- 读取数据表 ----------------

    def _read_sheets(self) -> None:
        webhook = self.src_webhook.text().strip()
        token = self.src_token.text().strip()
        if not webhook or not token:
            QMessageBox.warning(self, "配置不完整", "请先填写源表 Webhook 链接和脚本令牌")
            return
        if self.fetch_worker is not None and self.fetch_worker.isRunning():
            return

        self.btn_read.setEnabled(False)
        self.btn_read.setText("读取中…")
        self.statusBar().showMessage("正在读取数据表…")
        self.fetch_worker = FetchWorker(webhook, token, self)
        self.fetch_worker.done.connect(self._on_sheets_loaded)
        self.fetch_worker.failed.connect(self._on_sheets_failed)
        self.fetch_worker.start()

    def _reset_read_button(self) -> None:
        self.btn_read.setEnabled(True)
        self.btn_read.setText("读取数据表与字段")

    def _on_sheets_failed(self, message: str) -> None:
        self._reset_read_button()
        self.statusBar().showMessage("读取失败")
        logging.error("读取数据表失败：%s", message)
        QMessageBox.warning(self, "读取失败", message)

    @staticmethod
    def _payload_preview(payload: Any, limit: int = 300) -> str:
        try:
            text = json.dumps(payload, ensure_ascii=False)
        except (TypeError, ValueError):
            text = repr(payload)
        return text if len(text) <= limit else text[:limit] + "…"

    @staticmethod
    def _extract_sheets(payload: Any) -> list:
        if isinstance(payload, list):
            return payload
        if not isinstance(payload, dict):
            return []
        for key in ("sheets", "data", "result", "list"):
            value = payload.get(key)
            if isinstance(value, list):
                return value
            if isinstance(value, dict):
                for nested in ("sheets", "data", "result", "list"):
                    if isinstance(value.get(nested), list):
                        return value[nested]
        return []

    def _on_sheets_loaded(self, payload: Any) -> None:
        self._reset_read_button()
        preview = self._payload_preview(payload)

        if isinstance(payload, dict) and payload.get("success") is False:
            message = str(
                payload.get("error") or payload.get("message") or "源脚本执行失败"
            )
            logging.warning("读取数据表失败：%s（返回：%s）", message, preview)
            QMessageBox.warning(self, "读取失败", message)
            return

        sheets = self._extract_sheets(payload)
        normalized = []
        for sheet in sheets:
            if not isinstance(sheet, dict):
                continue
            sheet_id = sheet.get("id")
            if sheet_id in (None, ""):
                sheet_id = (
                    sheet.get("sheetId")
                    or sheet.get("sheet_id")
                    or sheet.get("SheetId")
                )
            if sheet_id in (None, ""):
                continue
            name = (
                sheet.get("name")
                or sheet.get("title")
                or sheet.get("sheetName")
                or str(sheet_id)
            )
            fields = [
                str(field).strip()
                for field in (sheet.get("fields") or [])
                if str(field).strip()
            ]
            normalized.append((str(sheet_id), str(name), fields))

        if not normalized:
            message = (
                "脚本没有返回数据表。请确认：\n"
                "1. Webhook 指向源多维表格的读取脚本；\n"
                "2. 脚本已粘贴最新版并保存；\n"
                f"3. 脚本实际返回：{preview}"
            )
            logging.warning(message)
            QMessageBox.warning(self, "没有数据表", message)
            return

        previous = self._current_sheet_id()
        self.sheets_cache = {}
        self.sheet_names = {}
        self.sheet_combo.blockSignals(True)
        self.sheet_combo.clear()
        for sheet_id, name, fields in normalized:
            self.sheets_cache[sheet_id] = fields
            self.sheet_names[sheet_id] = name
            self.sheet_combo.addItem(f"{name}（SheetId={sheet_id}）", sheet_id)
        self.sheet_combo.blockSignals(False)

        index = self.sheet_combo.findData(previous)
        self.sheet_combo.setCurrentIndex(index if index >= 0 else 0)
        self.statusBar().showMessage(f"读取到 {len(normalized)} 个数据表", 4000)
        logging.info("读取到 %d 个数据表", len(normalized))
        self._refresh_mapping(force=True)
        self._refresh_filter_fields()
        self._refresh_export_fields()

    # ---------------- 读取目标工作表 ----------------

    def _read_target_sheets(self) -> None:
        webhook = self.dst_webhook.text().strip()
        token = self.dst_token.text().strip()
        if not webhook or not token:
            QMessageBox.warning(
                self, "配置不完整", "请先填写目标 Webhook 链接和脚本令牌"
            )
            return
        if (
            self.target_sheets_worker is not None
            and self.target_sheets_worker.isRunning()
        ):
            return

        self.btn_read_target_sheets.setEnabled(False)
        self.btn_read_target_sheets.setText("读取中…")
        self.statusBar().showMessage("正在读取目标工作表…")
        self.target_sheets_worker = TargetSheetsWorker(webhook, token, self)
        self.target_sheets_worker.done.connect(self._on_target_sheets_loaded)
        self.target_sheets_worker.failed.connect(self._on_target_sheets_failed)
        self.target_sheets_worker.start()

    def _reset_target_sheets_button(self) -> None:
        self.btn_read_target_sheets.setEnabled(True)
        self.btn_read_target_sheets.setText("读取工作表")

    def _on_target_sheets_failed(self, message: str) -> None:
        self._reset_target_sheets_button()
        self.statusBar().showMessage("读取目标工作表失败")
        logging.error("读取目标工作表失败：%s", message)
        QMessageBox.warning(self, "读取失败", message)

    def _on_target_sheets_loaded(self, payload: Any) -> None:
        self._reset_target_sheets_button()
        if isinstance(payload, dict) and payload.get("success") is False:
            message = str(
                payload.get("error") or payload.get("message") or "目标脚本执行失败"
            )
            logging.warning("读取目标工作表失败：%s", message)
            QMessageBox.warning(self, "读取失败", message)
            return

        sheets = payload.get("sheets") if isinstance(payload, dict) else payload
        if isinstance(sheets, dict):
            sheets = sheets.get("sheets") or sheets.get("data") or []
        names: list[str] = []
        if isinstance(sheets, list):
            for item in sheets:
                if isinstance(item, str):
                    name = item.strip()
                elif isinstance(item, dict):
                    name = str(
                        item.get("name")
                        or item.get("title")
                        or item.get("sheetName")
                        or ""
                    ).strip()
                else:
                    name = ""
                if name and name not in names:
                    names.append(name)

        if not names:
            message = (
                "没有读取到目标工作表。请确认目标表格已粘贴最新版 "
                "airscript/target_write.js 并保存（需要支持 action=list）。"
            )
            logging.warning(message)
            QMessageBox.warning(self, "没有工作表", message)
            return

        current = self.dst_sheet.currentText().strip()
        self.dst_sheet.blockSignals(True)
        self.dst_sheet.clear()
        for name in names:
            self.dst_sheet.addItem(name)
        if current:
            self.dst_sheet.setCurrentText(current)
        else:
            self.dst_sheet.setCurrentIndex(-1)
            self.dst_sheet.setEditText("")
        self.dst_sheet.blockSignals(False)
        self.statusBar().showMessage(f"读取到 {len(names)} 个工作表", 4000)
        logging.info("读取到 %d 个工作表：%s", len(names), "、".join(names))

    # ---------------- 读取目标表头 ----------------

    def _read_target_columns(self) -> None:
        webhook = self.dst_webhook.text().strip()
        token = self.dst_token.text().strip()
        if not webhook or not token:
            QMessageBox.warning(
                self, "配置不完整", "请先填写目标 Webhook 链接和脚本令牌"
            )
            return
        if self.target_worker is not None and self.target_worker.isRunning():
            return

        self.btn_read_target.setEnabled(False)
        self.btn_read_target.setText("读取中…")
        self.statusBar().showMessage("正在读取目标表头…")
        self.target_worker = TargetColumnsWorker(
            webhook, token, self.dst_sheet.currentText().strip(), self
        )
        self.target_worker.done.connect(self._on_target_columns_loaded)
        self.target_worker.failed.connect(self._on_target_columns_failed)
        self.target_worker.start()

    def _reset_target_button(self) -> None:
        self.btn_read_target.setEnabled(True)
        self.btn_read_target.setText("读取目标表头")

    def _on_target_columns_failed(self, message: str) -> None:
        self._reset_target_button()
        self.statusBar().showMessage("读取目标表头失败")
        logging.error("读取目标表头失败：%s", message)
        QMessageBox.warning(self, "读取失败", message)

    def _on_target_columns_loaded(self, payload: Any) -> None:
        self._reset_target_button()
        columns = payload.get("columns") if isinstance(payload, dict) else payload
        parsed: list[dict] = []
        if isinstance(columns, list):
            for item in columns:
                if isinstance(item, dict):
                    letter = str(item.get("letter") or "").strip().upper()
                    name = str(item.get("name") or "").strip()
                elif isinstance(item, str):
                    letter, name = "", item.strip()
                else:
                    continue
                if not letter:
                    letter = column_letter(len(parsed) + 1)
                if letter or name:
                    parsed.append({"letter": letter, "name": name})

        if not parsed:
            message = (
                "没有读取到目标表头。请确认目标工作表表头行已有列名，"
                "并确认目标表格已粘贴最新版 airscript/target_write.js"
            )
            logging.warning(message)
            QMessageBox.information(self, "没有表头", message)
            return

        self.target_columns = parsed
        self.target_column_names = {
            column["letter"]: column["name"]
            for column in parsed
            if column["letter"]
        }
        # 用新的目标列重建下拉框：已有选择保留，未选择的按同名字段自动匹配
        self._set_mapping_entries(self._mapping_entries())
        logging.info(
            "目标表头：%s",
            "、".join(
                f"{column['letter']}={column['name'] or '空'}" for column in parsed
            ),
        )
        self.statusBar().showMessage(f"读取到 {len(parsed)} 个目标列", 4000)

    # ---------------- 同步 ----------------

    def _validate(self, show_box: bool) -> bool:
        missing = []
        if not self.src_webhook.text().strip():
            missing.append("源表 Webhook 链接")
        if not self.src_token.text().strip():
            missing.append("源表脚本令牌")
        if not self._current_sheet_id():
            missing.append("源数据表")
        if not self.dst_webhook.text().strip():
            missing.append("目标 Webhook 链接")
        if not self.dst_token.text().strip():
            missing.append("目标脚本令牌")
        if missing:
            message = "请先填写：" + "、".join(missing)
            logging.warning(message)
            if show_box:
                QMessageBox.warning(self, "配置不完整", message)
            return False
        return True

    def _sync_config_from_dict(self, data: dict) -> sync.Config:
        """从配置文件数据构建同步配置，供当前界面和后台配置共用。"""
        source = data.get("source") or {}
        target = data.get("target") or {}
        missing: list[str] = []
        if not str(source.get("webhook") or "").strip():
            missing.append("源表 Webhook")
        if not str(source.get("token") or "").strip():
            missing.append("源表脚本令牌")
        if not str(source.get("sheet_id") or "").strip():
            missing.append("源数据表")
        if not str(target.get("webhook") or "").strip():
            missing.append("目标 Webhook")
        if not str(target.get("token") or "").strip():
            missing.append("目标脚本令牌")
        if missing:
            raise ValueError("配置不完整：" + "、".join(missing))

        sheet_id: Any = str(source.get("sheet_id") or "").strip()
        if sheet_id.isdigit():
            sheet_id = int(sheet_id)
        columns_raw, target_columns_raw = mapping_values(
            normalize_mapping_entries(data.get("mapping"))
        )
        try:
            page_size = int(source.get("page_size") or 200)
        except (TypeError, ValueError):
            page_size = 200
        try:
            chunk_rows = int(target.get("chunk_rows") or 50)
        except (TypeError, ValueError):
            chunk_rows = 50

        return sync.Config(
            source_webhook=str(source.get("webhook") or "").strip(),
            source_token=str(source.get("token") or "").strip(),
            source_sheet_id=sheet_id,
            source_view_id=str(source.get("view_id") or "").strip(),
            source_page_size=max(50, min(1000, page_size)),
            target_webhook=str(target.get("webhook") or "").strip(),
            target_token=str(target.get("token") or "").strip(),
            target_sheet_name=str(target.get("sheet_name") or "").strip(),
            target_start_cell=str(target.get("start_cell") or "A1").strip() or "A1",
            target_clear=bool(target.get("clear", True)),
            target_chunk_rows=max(10, min(5000, chunk_rows)),
            columns_raw=columns_raw,
            include_header=bool(data.get("include_header", True)),
            target_columns_raw=target_columns_raw,
            target_fill_columns_raw=str(target.get("fill_columns") or "").strip(),
            attachment_mode=(
                "image" if str(target.get("attachment_mode") or "text") == "image" else "text"
            ),
            sanitize_enabled=bool(target.get("sanitize_enabled", False)),
            sanitize_rules=self._config_sanitize_rules(target),
            filter_rules=(
                normalize_filter_rules(data.get("filters"))
                if bool(data.get("filter_enabled", False))
                else []
            ),
            filter_match=(
                "any" if str(data.get("filter_match") or "all") == "any" else "all"
            ),
        )

    def _build_sync_config(self) -> sync.Config:
        return self._sync_config_from_dict(self._collect_form())

    def _start_sync(self, auto: bool) -> None:
        if self.export_worker is not None and self.export_worker.isRunning():
            logging.warning("导出任务正在运行，请稍后再同步")
            if not auto:
                self.statusBar().showMessage("导出任务正在运行，请稍后再同步", 5000)
            return
        if self._active_name or (self.worker is not None and self.worker.isRunning()):
            logging.warning("已有同步任务在运行，请稍后")
            if not auto:
                self.statusBar().showMessage("已有同步任务在运行，请稍后", 5000)
            return
        if not self._validate(show_box=not auto):
            return
        try:
            sync_config = self._build_sync_config()
        except ValueError as exc:
            logging.warning("%s", exc)
            if not auto:
                QMessageBox.warning(self, "配置不完整", str(exc))
            return

        self._save_config(silent=True)
        self._enqueue_sync(
            self.current_profile,
            sync_config,
            "定时触发" if auto else "手动触发",
        )

    def _enqueue_sync(self, name: str, config: sync.Config, reason: str) -> None:
        if self._active_name == name:
            logging.warning("配置「%s」正在同步，跳过重复触发（%s）", name, reason)
            return
        if any(item[0] == name for item in self.sync_queue):
            logging.warning("配置「%s」已在队列中，跳过重复触发（%s）", name, reason)
            return
        self.sync_queue.append((name, config, reason))
        position = len(self.sync_queue)
        logging.info(
            "配置「%s」加入同步队列（%s）%s",
            name,
            reason,
            f"，前面还有 {position - 1} 个" if position > 1 else "",
        )
        self._pump_sync_queue()

    def _pump_sync_queue(self) -> None:
        if self.worker is not None and self.worker.isRunning():
            return
        if self.export_worker is not None and self.export_worker.isRunning():
            self.statusBar().showMessage("导出任务运行中，同步任务等待…")
            return
        if not self.sync_queue:
            self._active_name = None
            self.btn_sync.setEnabled(True)
            return

        name, config, reason = self.sync_queue.pop(0)
        self._active_name = name
        self.btn_sync.setEnabled(False)
        self.btn_stop_sync.setEnabled(True)
        remaining = len(self.sync_queue)
        self.statusBar().showMessage(
            f"正在同步配置：{name}"
            + (f"（队列剩余 {remaining}）" if remaining else "")
        )
        logging.info(
            "开始同步配置「%s」（%s）%s",
            name,
            reason,
            f"，队列剩余 {remaining}" if remaining else "",
        )
        worker = SyncWorker(config, name, reason, self)
        worker.finished.connect(self._on_worker_finished)
        self.worker = worker
        worker.start()

    def _on_worker_finished(self) -> None:
        worker = self.worker
        if worker is None:
            return
        name = worker.name or self._active_name or self.current_profile
        ok = bool(worker.ok)
        message = worker.message or ("同步完成" if ok else "同步失败")
        if ok:
            logging.info("配置「%s」同步完成", name)
            self.statusBar().showMessage(f"配置「{name}」同步完成", 5000)
        elif message == "已停止同步":
            logging.warning("配置「%s」同步已停止", name)
            self.statusBar().showMessage(f"配置「{name}」同步已停止", 5000)
        else:
            logging.error("配置「%s」同步失败：%s", name, message)
            self.statusBar().showMessage(f"配置「{name}」同步失败：{message}", 8000)
        self.worker = None
        worker.deleteLater()
        self._active_name = None
        self.btn_stop_sync.setEnabled(False)
        self._pump_sync_queue()

    def _stop_sync(self) -> None:
        if self.sync_queue:
            logging.warning("已清空 %d 个排队中的同步任务", len(self.sync_queue))
            self.sync_queue.clear()
        worker = self.worker
        if worker is None:
            self.btn_stop_sync.setEnabled(False)
            return
        logging.warning("正在停止同步…")
        self.statusBar().showMessage("正在停止同步…")
        self.btn_stop_sync.setEnabled(False)
        worker.stop()

    # ---------------- 调度 ----------------

    def _apply_scheduler(self, *args) -> None:
        if self._loading_config:
            return
        current_data = self._collect_form()
        try:
            current_schedule = ScheduleConfig.from_dict(
                current_data.get("schedule") or {}
            )
        except Exception as exc:  # 配置异常时不影响界面使用
            logging.error("定时配置无效：%s", exc)
            self.scheduler = None
            self.profile_schedulers = {}
            self._update_next_run()
            return

        existing = self.profile_schedulers
        schedulers: dict[str, Scheduler] = {}
        warnings: dict[str, str] = {}

        def consider(name: str, data: dict, schedule: ScheduleConfig) -> None:
            try:
                self._sync_config_from_dict(data)
            except ValueError as exc:
                warnings[name] = str(exc)
                return
            old = existing.get(name)
            if old is not None and old.config.to_dict() == schedule.to_dict():
                schedulers[name] = old
            else:
                schedulers[name] = Scheduler(schedule)

        if current_schedule.enabled:
            consider(self.current_profile, current_data, current_schedule)

        for name in list_profiles():
            if name == self.current_profile:
                continue
            data = load_app_config(profile_path(name))
            schedule = ScheduleConfig.from_dict(data.get("schedule") or {})
            if not schedule.enabled:
                continue
            consider(name, data, schedule)

        self.profile_schedulers = schedulers
        self.scheduler = schedulers.get(self.current_profile)
        if self.scheduler is None and not current_schedule.enabled:
            # 仅用于界面显示「当前配置下次执行」
            self.scheduler = Scheduler(current_schedule)

        for name, reason in warnings.items():
            if self._scheduler_warnings.get(name) != reason:
                logging.warning("配置「%s」无法加入后台定时：%s", name, reason)
        self._scheduler_warnings = warnings

        names = sorted(schedulers)
        if names != self._scheduler_names:
            if names:
                logging.info("后台定时已启用：%s", "、".join(names))
            else:
                logging.info("后台定时未启用")
            self._scheduler_names = names
        self._update_next_run()

    def _update_next_run(self) -> None:
        count = len(self.profile_schedulers)
        suffix = f" ｜ 后台运行：{count} 个配置" if count else ""
        self.next_run_label.setToolTip(
            "后台已启用：" + "、".join(sorted(self.profile_schedulers))
            if count
            else ""
        )
        if self.current_profile in self._scheduler_warnings:
            self.next_run_label.setText("当前配置：配置不完整，未加入后台定时" + suffix)
            return
        if self.scheduler is None:
            self.next_run_label.setText("当前配置下次执行：—" + suffix)
            return
        try:
            upcoming = self.scheduler.next_run()
        except Exception:
            upcoming = None
        if upcoming:
            when, label = upcoming
            text = f"当前配置下次执行：{when:%m-%d %H:%M}（{label}）"
        elif self.schedule_enable.isChecked():
            text = "当前配置下次执行：—"
        else:
            text = "当前配置：未启用定时"
        self.next_run_label.setText(text + suffix)

    def _on_tick(self) -> None:
        self._follow_system_theme()
        self._update_next_run()
        due: list[tuple[str, list[str]]] = []
        for name, scheduler in list(self.profile_schedulers.items()):
            try:
                labels = scheduler.due()
            except Exception as exc:
                logging.error("定时判断失败（%s）：%s", name, exc)
                continue
            if labels:
                due.append((name, labels))

        for name, labels in due:
            try:
                data = (
                    self._collect_form()
                    if name == self.current_profile
                    else load_app_config(profile_path(name))
                )
                config = self._sync_config_from_dict(data)
            except ValueError as exc:
                logging.warning("配置「%s」定时触发失败：%s", name, exc)
                continue
            self._enqueue_sync(name, config, "、".join(labels))

    def _follow_system_theme(self) -> None:
        if str(self.theme_combo.currentData() or THEME_AUTO) != THEME_AUTO:
            return
        dark = is_system_dark()
        if dark != self._current_dark:
            self._current_dark = apply_theme(QApplication.instance(), THEME_AUTO)

    def _on_theme_changed(self, *args) -> None:
        mode = str(self.theme_combo.currentData() or THEME_AUTO)
        QSettings().setValue("theme", mode)
        self._current_dark = apply_theme(QApplication.instance(), mode)

    # ---------------- 日志 ----------------

    def _append_log(self, text: str) -> None:
        self.log_view.appendPlainText(text)

    def _clear_log(self) -> None:
        self.log_view.clear()

    # ---------------- 时间点 ----------------

    def _add_time_point(self) -> None:
        text = self.time_edit.time().toString("HH:mm")
        existing = [
            self.time_list.item(index).text()
            for index in range(self.time_list.count())
        ]
        if text in existing:
            return
        self.time_list.addItem(text)
        self.time_list.sortItems()
        self._apply_scheduler()

    def _remove_time_point(self) -> None:
        row = self.time_list.currentRow()
        if row < 0 and self.time_list.count() > 0:
            row = self.time_list.count() - 1
        if row >= 0:
            self.time_list.takeItem(row)

    # ---------------- 配置文件 ----------------

    def _setup_profiles(self) -> None:
        self._refresh_profiles()
        names = list_profiles()
        preferred = self._profile_hint.strip()
        if preferred not in names:
            preferred = str(QSettings().value("profile", DEFAULT_PROFILE))
        if preferred not in names:
            preferred = DEFAULT_PROFILE
        self.current_profile = preferred
        self.profile_combo.blockSignals(True)
        self.profile_combo.setCurrentText(preferred)
        self.profile_combo.blockSignals(False)
        QSettings().setValue("profile", preferred)
        self.app_config = load_app_config(profile_path(preferred))

    def _refresh_profiles(self, select: str | None = None) -> None:
        names = list_profiles()
        choice = select or self.profile_combo.currentText() or DEFAULT_PROFILE
        self.profile_combo.blockSignals(True)
        self.profile_combo.clear()
        for name in names:
            self.profile_combo.addItem(name)
        if choice not in names:
            choice = DEFAULT_PROFILE
        self.profile_combo.setCurrentText(choice)
        self.profile_combo.blockSignals(False)

    def _on_profile_changed(self, *args) -> None:
        name = self.profile_combo.currentText().strip()
        if not name or name == self.current_profile:
            return
        # 切换前先保存当前配置，避免编辑内容丢失
        self._save_config(silent=True)
        self.current_profile = name
        self.app_config = load_app_config(profile_path(name))
        self._apply_config(self.app_config)
        self._apply_scheduler()
        QSettings().setValue("profile", name)
        self.statusBar().showMessage(f"已切换到配置：{name}", 3000)
        logging.info("已加载配置：%s", profile_path(name))

    def _save_profile_as(self) -> None:
        default_name = (
            "配置2"
            if self.current_profile == DEFAULT_PROFILE
            else f"{self.current_profile}_副本"
        )
        name, ok = QInputDialog.getText(
            self, "另存为配置", "配置名称：", text=default_name
        )
        if not ok:
            return
        clean = sanitize_profile_name(name)
        if not clean:
            QMessageBox.warning(self, "名称无效", "请输入有效的配置名称")
            return
        if clean == DEFAULT_PROFILE:
            QMessageBox.warning(
                self, "名称无效", "「默认」是内置配置名称，请换一个名称"
            )
            return

        path = profile_path(clean)
        if path.exists():
            answer = QMessageBox.question(
                self, "覆盖配置", f"配置「{clean}」已存在，是否覆盖？"
            )
            if answer != QMessageBox.StandardButton.Yes:
                return

        data = self._collect_form()
        try:
            PROFILE_DIR.mkdir(parents=True, exist_ok=True)
            path.write_text(
                json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8"
            )
        except OSError as exc:
            logging.error("保存配置失败：%s", exc)
            QMessageBox.warning(self, "保存失败", f"无法写入 {path}：{exc}")
            return

        self.current_profile = clean
        self.app_config = data
        self._refresh_profiles(clean)
        self._apply_scheduler()
        QSettings().setValue("profile", clean)
        self.statusBar().showMessage(f"已保存配置：{clean}", 4000)
        logging.info("配置文件已保存到 %s", path)

    def _delete_profile(self) -> None:
        if self.current_profile == DEFAULT_PROFILE:
            QMessageBox.information(
                self, "无法删除", "「默认」配置是内置配置，不支持删除"
            )
            return

        name = self.current_profile
        answer = QMessageBox.question(
            self, "删除配置", f"确定删除配置「{name}」吗？此操作不可撤销。"
        )
        if answer != QMessageBox.StandardButton.Yes:
            return

        try:
            profile_path(name).unlink(missing_ok=True)
        except OSError as exc:
            logging.error("删除配置失败：%s", exc)
            QMessageBox.warning(self, "删除失败", str(exc))
            return

        self.current_profile = DEFAULT_PROFILE
        self.app_config = load_app_config(CONFIG_FILE)
        self._refresh_profiles(DEFAULT_PROFILE)
        self._apply_config(self.app_config)
        self._apply_scheduler()
        QSettings().setValue("profile", DEFAULT_PROFILE)
        logging.info("已删除配置：%s", name)
        self.statusBar().showMessage(f"已删除配置：{name}", 4000)

    # ---------------- 托盘 ----------------

    def _setup_tray(self) -> None:
        if not QSystemTrayIcon.isSystemTrayAvailable():
            return
        self.tray = QSystemTrayIcon(make_app_icon(), self)
        self.tray.setToolTip(APP_NAME)

        menu = QMenu(self)
        show_action = menu.addAction("显示主界面")
        show_action.triggered.connect(self._show_window)
        sync_action = menu.addAction("立即同步")
        sync_action.triggered.connect(lambda: self._start_sync(auto=False))
        menu.addSeparator()
        quit_action = menu.addAction("退出")
        quit_action.triggered.connect(self._quit_app)

        self.tray.setContextMenu(menu)
        self.tray.activated.connect(self._on_tray_activated)
        self.tray.show()

    def _on_tray_activated(self, reason: QSystemTrayIcon.ActivationReason) -> None:
        if reason in (
            QSystemTrayIcon.ActivationReason.Trigger,
            QSystemTrayIcon.ActivationReason.DoubleClick,
        ):
            self._show_window()

    def _show_window(self) -> None:
        self.setWindowState(
            self.windowState()
            & ~Qt.WindowState.WindowMinimized
            | Qt.WindowState.WindowActive
        )
        self.showNormal()
        self.raise_()
        self.activateWindow()

    def _confirm_exit(self) -> bool:
        answer = QMessageBox.question(
            self,
            "退出确认",
            "确定要退出程序吗？退出后将停止定时同步。",
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            QMessageBox.StandardButton.No,
        )
        return answer == QMessageBox.StandardButton.Yes

    def _quit_app(self) -> None:
        if not self._confirm_exit():
            
            return
        self._allow_quit = True
        self.close()
        QApplication.quit()

    def closeEvent(self, event) -> None:
        self._save_config(silent=True)
        if self.tray is not None and not self._allow_quit:
            event.ignore()
            self.hide()
            if not self._tray_tip_shown:
                self.tray.showMessage(
                    APP_NAME,
                    "程序已缩到系统托盘，仍在后台执行定时同步。",
                    QSystemTrayIcon.MessageIcon.Information,
                    3000,
                )
                self._tray_tip_shown = True
            return

        # 没有托盘、窗口关闭即退出时，也先确认一次
        if self.tray is None and not self._allow_quit and not self._confirm_exit():
            event.ignore()
            return

        if self.worker is not None and self.worker.isRunning():
            self.worker.wait(5000)
        if self.export_worker is not None and self.export_worker.isRunning():
            self.export_worker.wait(5000)
        if self.tray is not None:
            self.tray.hide()
        event.accept()
        QApplication.quit()


# --------------------------------------------------------------------------- #
# 入口
# --------------------------------------------------------------------------- #


def main() -> int:
    app = QApplication(sys.argv)
    app.setApplicationName(APP_NAME)
    app.setOrganizationName("WpsBitableSync")
    app.setStyle("Fusion")
    app.setFont(QFont("Microsoft YaHei UI", 9))
    app.setWindowIcon(make_app_icon())
    app.setQuitOnLastWindowClosed(False)

    apply_theme(app, str(QSettings().value("theme", THEME_AUTO) or THEME_AUTO))

    lock_path = Path(tempfile.gettempdir()) / "wps_bitable_sync_app.lock"
    lock = QLockFile(str(lock_path))
    if not lock.tryLock(100):
        # 已有实例在运行：通知它把窗口弹到前台，然后本次启动直接退出
        socket = QLocalSocket()
        socket.connectToServer(SERVER_NAME)
        if socket.waitForConnected(1000):
            socket.write(b"show")
            socket.flush()
            socket.waitForBytesWritten(1000)
            socket.disconnectFromServer()
        else:
            QMessageBox.information(
                None, APP_NAME, "程序已经在运行，请查看系统托盘图标。"
            )
        return 0

    QLocalServer.removeServer(SERVER_NAME)
    server = QLocalServer(app)
    if not server.listen(SERVER_NAME):
        logging.warning("本地唤醒服务启动失败：%s", server.errorString())

    profile_hint = ""
    for arg in sys.argv[1:]:
        if not arg.startswith("-"):
            profile_hint = arg
            break

    window = MainWindow(profile_hint)
    window._lock = lock  # 保持引用，进程退出时释放

    def _activate_window() -> None:
        while server.hasPendingConnections():
            connection = server.nextPendingConnection()
            if connection is not None:
                connection.readAll()
                connection.disconnectFromServer()
        window._show_window()

    server.newConnection.connect(_activate_window)

    # 开机自启动时以 --tray 启动，直接缩到托盘；没有托盘则正常显示
    if "--tray" in sys.argv and window.tray is not None:
        window.hide()
    else:
        window.show()
    return app.exec()


if __name__ == "__main__":
    sys.exit(main())
