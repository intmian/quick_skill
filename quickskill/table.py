"""Render only visible rows. Keep the original JSON index across filters."""

from dataclasses import dataclass
from typing import Optional

from PySide6.QtCore import QAbstractTableModel, QModelIndex, QRectF, Qt
from PySide6.QtGui import QColor, QFont, QPainter
from PySide6.QtWidgets import QStyle, QStyledItemDelegate

from .sequence import Plan, label
from .storage import compile_item
from .theme import colors as c
from .widgets import icon


@dataclass
class Row:
    values: tuple
    search: str
    error: str
    plan: Optional[Plan]


def describe(item, timing, toggle):
    name = item.get("name", "") or "未命名"
    hotkey = item["trigger_key"]
    raw = " ".join(s if isinstance(s, str) else s["action"] for s in item["sequence"])
    try:
        keys, macro = compile_item(item, toggle=toggle)
        plan = Plan(macro, timing)
        sequence = "  ›  ".join(s.label + (f" ×{s.count}" if s.count > 1 else "") for s in macro.steps)
        if macro.rounds > 1:
            sequence = f"{macro.rounds} 轮 · {sequence}"
        duration = f"{plan.total} ms" if plan.total < 10000 else f"{plan.total / 1000:g} s"
        values = (label(keys), name, sequence, duration, "操作")
        error = ""
    except ValueError as exc:
        values = (hotkey, name, raw, "待修复", "操作")
        error = str(exc)
        plan = None
    return Row(values, " ".join((*values, raw, hotkey)).casefold(), error, plan)


class Macros(QAbstractTableModel):
    titles = ("触发键", "名称", "按键序列", "时长", "操作")

    def __init__(self, parent):
        super().__init__(parent)
        self.rows = []
        self.visible = []

    def load(self, items, timing, toggle, query):
        self.rows = [describe(item, timing, toggle) for item in items]
        self.filter(query)

    def filter(self, query):
        self.beginResetModel()
        query = query.casefold().strip()
        self.visible = [i for i, row in enumerate(self.rows) if query in row.search]
        self.endResetModel()

    def rowCount(self, parent=QModelIndex()):
        return 0 if parent.isValid() else len(self.visible)

    def columnCount(self, parent=QModelIndex()):
        return len(self.titles)

    def headerData(self, section, orientation, role):
        if role == Qt.DisplayRole and orientation == Qt.Horizontal:
            return self.titles[section]

    def data(self, index, role):
        if not index.isValid():
            return
        row = self.rows[self.visible[index.row()]]
        if role == Qt.DisplayRole:
            return row.values[index.column()]
        if role == Qt.ToolTipRole:
            return row.error or row.values[index.column()]
        if role == Qt.UserRole:
            return row.error


class Cells(QStyledItemDelegate):
    def paint(self, painter, option, index):
        painter.save()
        rect = option.rect
        painter.setClipRect(rect)
        painter.setRenderHint(QPainter.Antialiasing)
        col = index.column()
        selected = bool(option.state & QStyle.State_Selected)
        hover = bool(option.state & QStyle.State_MouseOver)
        if selected or hover:
            painter.setPen(Qt.NoPen)
            painter.setBrush(QColor(c.selection if selected else c.soft))
            painter.drawRoundedRect(
                QRectF(rect.adjusted(-9 if col else 0, 1, 9 if col != 4 else 0, -1)), 8, 8
            )
        text = index.data()
        font = QFont(option.font)
        area = rect.adjusted(6, 0, -6, 0)
        if col == 0:
            self.trigger(painter, area, font, text, selected)
        elif col == 4:
            icon("more").paint(painter, area, Qt.AlignCenter)
        else:
            color = c.ink if col == 1 and text != "未命名" else c.muted
            if index.data(Qt.UserRole):
                color = c.error
            font.setPixelSize(13 if col == 1 else 12)
            if col == 1:
                font.setWeight(QFont.DemiBold)
            painter.setFont(font)
            painter.setPen(QColor(color))
            text = painter.fontMetrics().elidedText(text, Qt.ElideRight, area.width())
            painter.drawText(area, Qt.AlignVCenter | (Qt.AlignRight if col == 3 else Qt.AlignLeft), text)
        painter.restore()

    def trigger(self, painter, rect, font, text, selected):
        font.setWeight(QFont.DemiBold)
        font.setPixelSize(12)
        painter.setFont(font)
        x = rect.left() + 6
        y = rect.center().y() - 12
        parts = text.split("+")
        widths = [max(25, 14 + painter.fontMetrics().horizontalAdvance(key)) for key in parts]
        if sum(widths) + (len(parts) - 1) * 14 > rect.width() - 8:
            parts = [painter.fontMetrics().elidedText(text, Qt.ElideRight, rect.width() - 22)]
            widths = [rect.width() - 8]
        for i, (key, width) in enumerate(zip(parts, widths)):
            if i:
                painter.setPen(QColor(c.muted))
                painter.drawText(x, y, 14, 22, Qt.AlignCenter, "+")
                x += 14
            painter.setPen(Qt.NoPen)
            painter.setBrush(QColor(c.accent if selected else c.key_edge))
            painter.drawRoundedRect(QRectF(x, y, width, 24), 5, 5)
            painter.setBrush(QColor(c.accent if selected else c.key))
            painter.drawRoundedRect(QRectF(x, y, width, 23), 5, 5)
            painter.setPen(QColor(c.on_accent if selected else c.ink))
            painter.drawText(x, y, width, 23, Qt.AlignCenter, key)
            x += width
