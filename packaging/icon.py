"""Render the vector mark into Windows PNG icon entries."""

import struct
from pathlib import Path

from PySide6.QtCore import QBuffer, QIODevice, Qt
from PySide6.QtGui import QImage, QPainter
from PySide6.QtSvg import QSvgRenderer

root = Path(__file__).resolve().parents[1]
svg = QSvgRenderer(str(root / "quickskill/logo.svg"))
sizes = [16, 24, 32, 48, 64, 128, 256]
header = struct.pack("<HHH", 0, 1, len(sizes))
images = b""
for n in sizes:
    image = QImage(n, n, QImage.Format_ARGB32)
    image.fill(Qt.transparent)
    painter = QPainter(image)
    svg.render(painter)
    painter.end()
    buffer = QBuffer()
    buffer.open(QIODevice.WriteOnly)
    if not image.save(buffer, "PNG"):
        raise RuntimeError("PNG encoder missing")
    data = bytes(buffer.data())
    header += struct.pack(
        "<BBBBHHII", n % 256, n % 256, 0, 0, 1, 32, len(data), 6 + len(sizes) * 16 + len(images)
    )
    images += data
(root / "packaging/quickskill.ico").write_bytes(header + images)
