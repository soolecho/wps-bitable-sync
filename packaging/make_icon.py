"""生成安装包与可执行文件使用的 app.ico（不依赖 Pillow）。

用法：python packaging/make_icon.py build/app.ico
"""

from __future__ import annotations

import struct
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from PyQt6.QtCore import QBuffer, QByteArray
from PyQt6.QtWidgets import QApplication

import gui

SIZES = (16, 24, 32, 48, 64, 128, 256)


def png_bytes(icon, size: int) -> bytes:
    pixmap = icon.pixmap(size, size)
    data = QByteArray()
    buffer = QBuffer(data)
    buffer.open(QBuffer.OpenModeFlag.WriteOnly)
    pixmap.save(buffer, "PNG")
    buffer.close()
    return bytes(data)


def write_ico(path: Path) -> None:
    app = QApplication.instance() or QApplication([])
    icon = gui.make_app_icon()
    frames = [(size, png_bytes(icon, size)) for size in SIZES]

    header = struct.pack("<HHH", 0, 1, len(frames))
    offset = 6 + 16 * len(frames)
    entries = b""
    payload = b""
    for size, data in frames:
        width = 0 if size >= 256 else size
        height = 0 if size >= 256 else size
        entries += struct.pack(
            "<BBBBHHII", width, height, 0, 0, 1, 32, len(data), offset
        )
        offset += len(data)
        payload += data

    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_bytes(header + entries + payload)
    app.quit()


def main() -> None:
    target = Path(sys.argv[1]) if len(sys.argv) > 1 else Path("build/app.ico")
    write_ico(target)
    print(target)


if __name__ == "__main__":
    main()
