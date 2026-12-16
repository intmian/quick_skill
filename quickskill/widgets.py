from functools import lru_cache
from pathlib import Path

from PySide6.QtCore import QElapsedTimer, QEvent, QRectF, QSize, Qt, QTimer, Signal
from PySide6.QtGui import QColor, QFont, QIcon, QPainter, QPen, QPixmap
from PySide6.QtSvg import QSvgRenderer
from PySide6.QtWidgets import (
    QComboBox,
    QFrame,
    QHBoxLayout,
    QLabel,
    QListView,
    QPushButton,
    QScrollArea,
    QSizePolicy,
    QStyle,
    QStyledItemDelegate,
    QVBoxLayout,
    QWidget,
)

from .sequence import MOUSE, label
from .theme import colors as c

LOGO = (Path(__file__).with_name("logo.svg")).read_text(encoding="utf-8")
ICONS = {
    "layers": "M2 7l10-5 10 5-10 5zM2 12l10 5 10-5M2 17l10 5 10-5",
    "sun": "M16 12a4 4 0 1 1-8 0 4 4 0 1 1 8 0M12 2v2M12 20v2M2 12h2M20 12h2M5 5l1.5 1.5M17.5 17.5L19 19M5 19l1.5-1.5M17.5 6.5L19 5",
    "moon": "M21 14a9 9 0 1 1-11-11 9 9 0 0 0 11 11Z",
    "wave": "M3 10v4m4-8v12m5-15v18m5-14v10m4-7v4",
    "mouse": "M5 9a7 7 0 1 1 14 0v6a7 7 0 1 1-14 0zM12 6v4",
    "plus": "M12 5v14M5 12h14",
    "play": "M6 4l13 8-13 8z",
    "stop": "M5 5h14v14H5z",
    "help": "M22 12a10 10 0 1 1-20 0 10 10 0 1 1 20 0M9 9a3 3 0 1 1 4 3l-1 1v1M12 17v.2",
    "gear": "M3 7h4m4 0h10M3 17h10m4 0h4M7 7a2 2 0 1 0 4 0 2 2 0 1 0-4 0M13 17a2 2 0 1 0 4 0 2 2 0 1 0-4 0",
    "folder": "M2 6q0-2 2-2h5l3 3h8q2 0 2 2v9q0 2-2 2H4q-2 0-2-2z",
    "edit": "M4 16L16 4q1-1 2 0l2 2q1 1 0 2L8 20l-5 1zM14 6l4 4",
    "trash": "M3 6h18M9 6V3h6v3M5 6l1 15h12l1-15M10 10v7M14 10v7",
    "copy": "M9 8h12v13H9zM5 16H3V3h12v2",
    "clock": "M22 12a10 10 0 1 1-20 0 10 10 0 1 1 20 0M12 6v6l4 2",
    "more": "M5 12v.1M12 12v.1M19 12v.1",
    "import": "M12 3v12M7 10l5 5 5-5M4 15v5h16v-5",
    "keys": "M2 5h20v14H2zM6 9h.5M10 9h.5M14 9h.5M18 9h.5M7 14h10",
    "search": "M17 10a7 7 0 1 1-14 0 7 7 0 1 1 14 0M15 15l6 6",
    "exit": "M11 4H4v16h7M9 12h12l-4-4M21 12l-4 4",
}


def icon(name, color=None):
    return render_icon(name, color or c.muted)


@lru_cache(maxsize=64)
def render_icon(name, color):
    canvas = QPixmap(96, 96)
    canvas.fill(Qt.transparent)
    svg = '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24">'
    if name == "logo":
        svg = LOGO.replace("#122D29", color)
    else:
        width = 3.5 if name == "more" else 1.8
        svg += f'<path d="{ICONS[name]}" stroke="{color}" fill="none" stroke-width="{width}" stroke-linecap="round" stroke-linejoin="round"/>'
    painter = QPainter(canvas)
    QSvgRenderer((svg if name == "logo" else svg + "</svg>").encode()).render(painter)
    painter.end()
    return QIcon(canvas)


def box(parent=None, vertical=False, gap=10, pad=0):
    layout = (QVBoxLayout if vertical else QHBoxLayout)(parent)
    layout.setContentsMargins(pad, pad, pad, pad)
    layout.setSpacing(gap)
    return layout


def caption(text, style=""):
    result = QLabel(text)
    result.setTextFormat(Qt.PlainText)
    result.setObjectName(style)
    return result


def button(text, fn=None, style="", symbol=None, tip=""):
    b = QPushButton(text)
    b.setAutoDefault(False)
    b.setObjectName(style)
    if symbol:
        b.setProperty("symbol", symbol)
        update_icon(b)
        b.setIconSize(QSize(16, 16))
    if fn:
        b.clicked.connect(fn)
    if tip:
        b.setToolTip(tip)
        b.setAccessibleName(tip)
    return b


def update_icon(b):
    style = b.objectName()
    if b.property("symbol"):
        b.setIcon(
            icon(
                b.property("symbol"),
                c.on_accent
                if style in ("primary", "danger")
                else c.accent
                if style == "link"
                else c.muted,
            )
        )


def rule():
    f = QFrame()
    f.setObjectName("rule")
    f.setFixedHeight(1)
    return f


def slot_title(slot):
    name = label(slot.step.keys) or "等待"
    if slot.step.count > 1:
        name += f" {slot.iteration}/{slot.step.count}"
    return name


class ChoiceDelegate(QStyledItemDelegate):
    """Keep the saved choice marked as keyboard or pointer focus moves."""

    def sizeHint(self, option, index):
        return QSize(
            option.fontMetrics.horizontalAdvance(index.data()) + 52,
            max(34, option.fontMetrics.height() + 14),
        )

    def paint(self, painter, option, index):
        checked = self.parent().currentIndex() == index.row()
        focused = option.state & (QStyle.State_Selected | QStyle.State_MouseOver)
        rect = option.rect.adjusted(4, 1, -4, -1)
        painter.save()
        painter.setRenderHint(QPainter.Antialiasing)
        if focused or checked:
            painter.setPen(Qt.NoPen)
            painter.setBrush(QColor(c.keys_bg if checked else c.hover))
            painter.drawRoundedRect(rect, 5, 5)
        painter.setFont(option.font)
        painter.setPen(QColor(c.keys if checked else c.ink))
        painter.drawText(rect.adjusted(10, 0, -24, 0), Qt.AlignVCenter | Qt.AlignLeft, index.data())
        if checked:
            x, y = rect.right() - 18, rect.center().y()
            painter.setPen(QPen(QColor(c.accent), 1.8, Qt.SolidLine, Qt.RoundCap))
            painter.drawLine(x, y, x + 3, y + 3)
            painter.drawLine(x + 3, y + 3, x + 9, y - 4)
        painter.restore()


class ChoiceBox(QComboBox):
    def __init__(self, choices):
        super().__init__()
        view = QListView()
        view.setMouseTracking(True)
        view.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        self.setView(view)
        self.setItemDelegate(ChoiceDelegate(self))
        self.addItems(choices)
        self.setMinimumWidth(max(self.fontMetrics().horizontalAdvance(s) for s in choices) + 56)


class Strip(QWidget):
    """A scrollable, labeled sequence. Widths expand for holds and waits."""

    clicked = Signal(int)

    def __init__(self):
        super().__init__()
        self.slots = ()
        self.spans = []
        self.current = -1
        self.setFixedHeight(77)
        self.setObjectName("body")

    def load(self, slots):
        self.slots = slots
        self.current = -1
        self.setAccessibleName("，".join(f"{s.start} 毫秒 {s.step.label}" for s in slots))
        self.reflow()

    def reflow(self):
        widths = []
        weights = []
        for slot in self.slots:
            ms = slot.end - slot.start
            title = slot_title(slot)
            widths.append(
                max(
                    62,
                    self.fontMetrics().horizontalAdvance(title) + 28,
                    self.fontMetrics().horizontalAdvance(f"{slot.cycle}轮 · {slot.start} ms") + 6,
                )
            )
            weights.append(min(5, 1 + (ms / 80) ** 0.65))
        viewport = self.parentWidget().width()
        total = sum(widths) + 5 * len(widths)
        extra = min(max(0, viewport - total), len(widths) * 160)
        weight_sum = sum(weights)
        x = 0.0
        self.spans = []
        for width, weight in zip(widths, weights):
            left = round(x)
            x += width + 5 + extra * weight / weight_sum
            self.spans.append((left, round(x) - left - 5))
        self.setFixedWidth(max(viewport, round(x)))
        self.update()

    def mousePressEvent(self, event):
        if event.button() == Qt.LeftButton:
            for i, (x, width) in enumerate(self.spans):
                if x <= event.position().x() < x + width:
                    self.clicked.emit(i)
                    return
        super().mousePressEvent(event)

    def paintEvent(self, event):
        painter = QPainter(self)
        painter.setRenderHint(QPainter.Antialiasing)
        font = QFont(self.font())
        font.setPixelSize(11)
        for i, (slot, (x, width)) in enumerate(zip(self.slots, self.spans)):
            if x + width < event.rect().left() or x > event.rect().right():
                continue
            keys = slot.step.keys
            active = i == self.current
            if not keys:
                fg, bg = c.wait, c.wait_bg
            elif any(k in MOUSE for k in keys):
                fg, bg = c.mouse, c.mouse_bg
            else:
                fg, bg = c.keys, c.keys_bg
            font.setWeight(QFont.Normal)
            font.setPixelSize(11)
            painter.setFont(font)
            painter.setPen(QColor(c.muted))
            painter.drawText(
                x, 0, width, 16, Qt.AlignLeft | Qt.AlignVCenter, f"{slot.cycle}轮 · {slot.start} ms"
            )
            painter.setPen(QColor(c.tick))
            for tick in range(x + 1, x + width, 8):
                painter.drawLine(tick, 24, tick, 18 if tick == x + 1 else 22)
            painter.setPen(Qt.NoPen)
            painter.setBrush(QColor(fg if active else bg))
            painter.drawRoundedRect(QRectF(x, 28, width, 47), 6, 6)
            if not keys and not active:
                painter.save()
                painter.setClipRect(x + 4, 29, width - 8, 45)
                painter.setPen(QPen(QColor(c.stripe), 1))
                for dx in range(-40, width, 9):
                    painter.drawLine(x + dx, 74, x + dx + 44, 30)
                painter.restore()
            painter.setPen(QColor(c.on_accent if active else fg))
            painter.drawText(x, 52, width, 19, Qt.AlignCenter, f"{slot.end - slot.start} ms")
            font.setPixelSize(13)
            font.setWeight(QFont.DemiBold)
            painter.setFont(font)
            painter.drawText(x, 31, width, 22, Qt.AlignCenter, slot_title(slot))
        painter.end()


class Preview(QWidget):
    progress = Signal(int, int)
    PAGE = 64

    def __init__(self, collapsible=False):
        super().__init__()
        layout = box(self, True, 3)
        layout.addWidget(rule())
        head = box(gap=7)
        self.graphic = caption("")
        self.graphic.setPixmap(icon("wave", c.accent).pixmap(16, 16))
        head.addWidget(self.graphic)
        self.expand = button("展开执行顺序", self.expand_order, "link")
        self.expand.setCheckable(True)
        self.expand.setVisible(collapsible)
        self.expand.setChecked(not collapsible)
        head.addWidget(self.expand)
        self.summary = caption("", "muted")
        self.summary.setSizePolicy(QSizePolicy.Ignored, QSizePolicy.Preferred)
        head.addWidget(self.summary, 1)
        self.back = button("‹", lambda: self.turn(-1), "flat", tip="上一页")
        self.next = button("›", lambda: self.turn(1), "flat", tip="下一页")
        self.number = caption("", "small")
        for control in (self.back, self.number, self.next):
            head.addWidget(control)
        self.plan = None
        self.play = button(" 模拟播放", self.toggle, "flat", "play", "只高亮动作，不发送按键")
        head.addWidget(self.play)
        layout.addLayout(head)
        self.strip = Strip()
        self.scroll = QScrollArea()
        self.scroll.setFrameShape(QFrame.NoFrame)
        self.scroll.setFixedHeight(84)
        self.scroll.setVerticalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        self.scroll.setWidget(self.strip)
        self.scroll.viewport().installEventFilter(self)
        self.scroll.setSizePolicy(QSizePolicy.Ignored, QSizePolicy.Fixed)
        layout.addWidget(self.scroll)
        self.scroll.setVisible(not collapsible)
        self.timer = QTimer(self)
        self.timer.setInterval(16)
        self.timer.timeout.connect(self.tick)
        self.elapsed = QElapsedTimer()

    def eventFilter(self, obj, event):
        if event.type() == QEvent.Resize and obj is self.scroll.viewport():
            self.strip.reflow()
        return super().eventFilter(obj, event)

    def load(self, plan):
        self.stop()
        self.plan = plan
        self.offset = 0
        self.play.setEnabled(bool(plan))
        self.expand.setEnabled(bool(plan))
        self.show_page()
        self.describe()

    def describe(self):
        p = self.plan
        text = "添加按键后即可预览"
        if p:
            prefix = f"每轮 {p.duration} ms × {p.macro.rounds} 轮 · " if p.macro.rounds > 1 else ""
            text = f"{prefix}共 {p.actions} 次操作 · {'约 ' if p.timing.jitter else ''}{p.total} ms"
        self.summary.setText(text)
        self.summary.setToolTip(text)

    def expand_order(self):
        opened = self.expand.isChecked()
        self.scroll.setVisible(opened)
        self.expand.setText("收起执行顺序" if opened else "展开执行顺序")
        self.show_page()

    def turn(self, direction):
        self.stop()
        self.offset += direction * self.PAGE
        self.show_page()

    def show_page(self):
        self.waiting = False
        p = self.plan
        size = p.size * p.macro.rounds if p else 0
        for control in (self.back, self.number, self.next):
            control.setVisible(self.expand.isChecked() and size > self.PAGE)
        self.number.setText(f"{self.offset // self.PAGE + 1}/{(size + self.PAGE - 1) // self.PAGE}")
        self.back.setEnabled(self.offset > 0)
        self.next.setEnabled(self.offset + self.PAGE < size)
        self.strip.load(tuple(p.page(self.offset, self.PAGE)) if p else ())
        self.scroll.horizontalScrollBar().setValue(0)

    def stop(self):
        self.timer.stop()
        self.strip.current = -1
        self.strip.update()
        self.play.setText(" 模拟播放")
        self.play.setIcon(icon("play"))
        self.progress.emit(-1, 0)
        self.describe()

    def toggle(self):
        if self.timer.isActive():
            self.stop()
        elif self.plan:
            self.elapsed.start()
            self.timer.start()
            self.play.setText(" 停止预览")
            self.play.setIcon(icon("stop"))
            self.tick()

    def tick(self):
        now = self.elapsed.elapsed()
        p = self.plan
        if now >= p.total + 180:
            self.stop()
            return
        absolute, card, n, cycle = p.locate(now)
        page = absolute // self.PAGE * self.PAGE
        if page != self.offset:
            self.offset = page
            self.show_page()
        index = absolute - page
        waiting = cycle < p.macro.rounds and now >= (cycle - 1) * p.period + p.duration
        if waiting:
            if not self.waiting:
                self.strip.current = -1
                self.strip.update()
                self.progress.emit(-1, 0)
                self.summary.setText(f"第 {cycle}/{p.macro.rounds} 轮完成 · 等待 {p.macro.gap} ms")
                self.waiting = True
            return
        self.waiting = False
        if index != self.strip.current:
            self.strip.current = index
            x, width = self.strip.spans[index]
            self.scroll.ensureVisible(x + width // 2, 40, width // 2 + 2, 0)
            self.strip.update()
            step = p.macro.steps[card]
            self.summary.setText(f"第 {cycle}/{p.macro.rounds} 轮 · 第 {card + 1} 步 · {n}/{step.count}")
            self.progress.emit(card, n)


class KeyArt(QWidget):
    """The empty state shows the same shortcut as the editable example."""

    def __init__(self):
        super().__init__()
        self.setFixedSize(310, 112)

    def paintEvent(self, event):
        p = QPainter(self)
        p.setRenderHint(QPainter.Antialiasing)
        for i in range(-15, 16):
            for j in range(-5, 6):
                alpha = int(120 - 7 * abs(i) - 11 * abs(j))
                if alpha > 0:
                    p.setPen(QPen(QColor(126, 132, 157, alpha), 1.7, Qt.SolidLine, Qt.RoundCap))
                    p.drawPoint(155 + i * 10, 55 + j * 10)
        p.translate(155, 53)
        p.rotate(-10)
        for x, y, w, t, bright in [(-81, -29, 79, "Alt", False), (17, -30, 62, "Q", True)]:
            p.setPen(Qt.NoPen)
            p.setBrush(QColor(c.accent if bright else c.border))
            p.drawRoundedRect(QRectF(x, y + 4, w, 56), 10, 10)
            p.setBrush(QColor(c.keys_bg if bright else c.button))
            p.setPen(QPen(QColor(c.accent if bright else c.tick), 1.5))
            p.drawRoundedRect(QRectF(x, y, w, 56), 10, 10)
            font = QFont("Arial")
            font.setBold(True)
            font.setPixelSize(23)
            p.setFont(font)
            p.setPen(QColor(c.keys if bright else c.ink))
            p.drawText(QRectF(x, y, w, 56), Qt.AlignCenter, t)
        p.setPen(QPen(QColor(c.accent), 2.4, Qt.SolidLine, Qt.RoundCap))
        for x, y, dx, dy in [
            (90, -26, 8, -7),
            (94, -15, 12, -1),
            (89, -5, 7, 4),
            (-98, 20, -9, 6),
            (-97, 10, -12, 0),
        ]:
            p.drawLine(x, y, x + dx, y + dy)
        p.end()
