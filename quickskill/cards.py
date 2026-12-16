"""Card canvas, focus-scoped key recording and timing controls."""

from dataclasses import asdict

from PySide6.QtCore import QEvent, QRect, Qt, Signal
from PySide6.QtGui import QColor, QFont, QKeySequence, QPainter, QPen
from PySide6.QtWidgets import QApplication, QGridLayout, QPushButton, QSpinBox, QWidget

from .sequence import MODIFIERS, MOUSE, VK, Jitter, label
from .theme import colors as c
from .widgets import caption

MOD_KEYS = {Qt.Key_Control: "ctrl", Qt.Key_Shift: "shift", Qt.Key_Alt: "alt", Qt.Key_Meta: "win"}
FLAGS = {
    Qt.ControlModifier: "ctrl",
    Qt.AltModifier: "alt",
    Qt.ShiftModifier: "shift",
    Qt.MetaModifier: "win",
}


def key_name(event):
    if event.key() in MOD_KEYS:
        return MOD_KEYS[event.key()]
    name = QKeySequence(event.key()).toString().lower()
    if event.modifiers() & Qt.KeypadModifier:
        if name.isdigit():
            return "num" + name
        name = {"*": "multiply", "+": "add", "-": "subtract", "/": "divide", ".": "decimal"}.get(
            name, name
        )
    return {
        "pgdown": "pagedown",
        "pgup": "pageup",
        "pgdn": "pagedown",
        "del": "delete",
        "ins": "insert",
        "return": "enter",
        "space": "space",
        "print": "printscreen",
        chr(96): "grave",
    }.get(name, name)


def modifiers(event):
    return [key for flag, key in FLAGS.items() if event.modifiers() & flag]


class Recorder(QPushButton):
    """Only consumes key events when explicitly armed and focused."""

    captured = Signal(tuple)
    changed = Signal(bool)
    warning = Signal(str)
    pending_text = Signal(str)

    def __init__(self):
        super().__init__("连续录入")
        self.setAutoDefault(False)
        self.recording = False
        self.clicked.connect(self.toggle)

    def toggle(self):
        if self.recording:
            self.stop()
        else:
            self.start()

    def start(self, mode="continuous"):
        self.mode = mode
        self.chord_keys = []
        self.pending = set()
        self.recording = True
        self.setFocus()
        self.setText("结束录入 · Esc" if mode == "continuous" else "取消 · Esc")
        self.changed.emit(True)

    def stop(self):
        if self.recording:
            self.recording = False
            self.setText("连续录入")
            self.setToolTip("")
            self.changed.emit(False)

    def focusOutEvent(self, event):
        self.stop()
        super().focusOutEvent(event)

    def event(self, event):
        if getattr(self, "recording", False):
            if event.type() == QEvent.ShortcutOverride:
                event.accept()
                return True
            if event.type() in (QEvent.KeyPress, QEvent.KeyRelease):
                if not event.isAutoRepeat():
                    self.handle(event)
                return True
        return super().event(event)

    def handle(self, event):
        key = key_name(event)
        if event.key() == Qt.Key_Escape:
            self.stop()
            return
        if self.mode == "key":
            if event.type() == QEvent.KeyPress:
                if key in VK:
                    self.captured.emit((key,))
                else:
                    self.warning.emit("无法识别此键，请重试")
            return
        if self.mode in ("combo", "replace"):
            # One action captures overlapping ordinary keys as well as modifiers.
            if event.type() == QEvent.KeyRelease:
                if key in self.chord_keys:
                    if self.mode == "combo" and len(self.chord_keys) < 2:
                        self.chord_keys.clear()
                        self.pending_text.emit("请同时按下至少两个键")
                        self.warning.emit("组合键需要至少两个键，请按住第一个再按第二个")
                        return
                    ordered = [k for k in MODIFIERS if k in self.chord_keys]
                    ordered.extend(k for k in self.chord_keys if k not in MODIFIERS)
                    self.captured.emit(tuple(ordered))
                return
            if key not in VK:
                self.chord_keys.clear()
                self.pending_text.emit("请重新按下按键")
                self.warning.emit("无法识别，松开后重试，或用「选键」添加")
                return
            for k in modifiers(event) + [key]:
                if k not in self.chord_keys:
                    self.chord_keys.append(k)
            if len(self.chord_keys) > 6:
                self.stop()
                self.warning.emit("一个组合最多 6 个键，请重新录入")
            else:
                self.pending_text.emit("正在录入  ·  " + label(self.chord_keys))
            return
        if event.type() == QEvent.KeyRelease:
            if key in self.pending:
                keys = tuple(k for k in MODIFIERS if k in self.pending)
                self.pending.clear()
                self.captured.emit(keys)
            return
        if key in MODIFIERS:
            self.pending.add(key)
        else:
            self.pending.clear()
            if key in VK:
                self.captured.emit(tuple(modifiers(event) + [key]))
            else:
                self.warning.emit("未识别此键，可用「选键」添加")


def spin(maximum=60000, minimum=0, suffix=" ms"):
    control = QSpinBox()
    control.setRange(minimum, maximum)
    control.setSuffix(suffix)
    control.setKeyboardTracking(False)
    return control


class Percentages(QWidget):
    changed = Signal()

    def __init__(self):
        super().__init__()
        grid = QGridLayout(self)
        grid.setContentsMargins(0, 0, 0, 0)
        self.inputs = {}
        for i, (key, title) in enumerate(
            zip(asdict(Jitter()), ("按下间隔", "按住时长", "等待时长", "次间隔", "轮间隔"))
        ):
            v = spin(100, 0, " %")
            v.setPrefix("± ")
            v.valueChanged.connect(lambda _: self.changed.emit())
            self.inputs[key] = v
            grid.addWidget(caption(title, "muted"), 0, i)
            grid.addWidget(v, 1, i)

    def load(self, amounts):
        for k, v in asdict(amounts).items():
            self.inputs[k].setValue(v)

    def value(self):
        return Jitter(**{k: v.value() for k, v in self.inputs.items()})


class Cards(QWidget):
    """Paint only visible cards, including while dragging in a long macro."""

    selected = Signal(int)
    replace = Signal()
    insert = Signal(int)
    moved = Signal(int, int)
    commands = Signal(str)
    menu = Signal(int, object)
    height_card = 76

    def __init__(self, scroll):
        super().__init__()
        self.scroll = scroll
        self.setFocusPolicy(Qt.StrongFocus)
        self.setMouseTracking(True)
        self.steps = ()
        self.rects = []
        self.current = -1
        self.playing = -1
        self.drag = None
        self.target = -1
        self.hover = -1
        self.setAccessibleName("动作序列")
        scroll.setWidget(self)
        scroll.viewport().installEventFilter(self)

    def eventFilter(self, obj, event):
        if event.type() == QEvent.Resize:
            self.reflow()
        return False

    def load(self, steps, index, hold):
        self.steps = steps
        self.hold = hold
        self.current = index
        self.hover = self.target = -1
        self.drag = None
        self.reflow()
        self.reveal(index)

    def reflow(self):
        width = max(1, self.scroll.viewport().width())
        x = y = 3
        self.rects = []
        for i in range(len(self.steps) + 1):
            size = 58
            if i < len(self.steps):
                step = self.steps[i]
                title = label(step.keys) or "等待"
                size = max(
                    102, self.fontMetrics().horizontalAdvance(title) + 35 + (55 if step.count > 1 else 0)
                )
            size = min(size, max(1, width - 6))
            if x > 3 and x + size > width - 3:
                x = 3
                y += self.height_card + 10
            self.rects.append(QRect(x, y, size, self.height_card))
            x += size + 18
        self.setFixedSize(width, y + self.height_card + 4)
        self.update()

    def reveal(self, index):
        if 0 <= index < len(self.rects):
            self.scroll.ensureVisible(0, self.rects[index].center().y(), 0, 42)

    def progress(self, index, n):
        self.playing = index
        self.iteration = n
        self.reveal(index)
        self.update()

    def hit(self, point):
        for i, r in enumerate(self.rects):
            if r.contains(point):
                return i
        return -1

    def gap_at(self, point):
        for i, r in enumerate(self.rects):
            if i and QRect(r.left() - 18, r.top(), 18, r.height()).contains(point):
                return i
        return -1

    def mousePressEvent(self, event):
        point = event.position().toPoint()
        index = self.hit(point)
        if event.button() != Qt.LeftButton:
            return
        if index < 0:
            gap = self.gap_at(point)
            if gap >= 0:
                self.insert.emit(gap)
        elif index == len(self.steps):
            self.insert.emit(index)
        else:
            self.selected.emit(index)
            if (
                self.steps[index].count > 1
                and point.x() > self.rects[index].right() - 50
                and point.y() < self.rects[index].top() + 28
            ):
                self.commands.emit("count")
            else:
                self.drag = point

    def mouseDoubleClickEvent(self, event):
        if 0 <= self.hit(event.position().toPoint()) < len(self.steps):
            self.drag = None
            self.replace.emit()

    def mouseMoveEvent(self, event):
        point = event.position().toPoint()
        self.hover = self.gap_at(point)
        if (
            self.drag is not None
            and event.buttons() & Qt.LeftButton
            and (point - self.drag).manhattanLength() >= QApplication.startDragDistance()
        ):
            self.scroll.ensureVisible(0, point.y(), 0, 32)
            self.target = min(
                range(len(self.rects)), key=lambda i: (point - self.rects[i].center()).manhattanLength()
            )
        self.update()

    def leaveEvent(self, event):
        self.hover = -1
        self.update()

    def mouseReleaseEvent(self, event):
        target = self.target
        self.drag = None
        self.target = -1
        if target >= 0:
            self.moved.emit(self.current, min(target, len(self.steps) - 1))
        self.update()

    def contextMenuEvent(self, event):
        index = self.hit(event.pos())
        if 0 <= index < len(self.steps):
            self.selected.emit(index)
            self.menu.emit(index, event.globalPos())

    def keyPressEvent(self, event):
        for seq, action in (
            (QKeySequence.Copy, "copy"),
            (QKeySequence.Paste, "paste"),
            (QKeySequence.Delete, "delete"),
        ):
            if event.matches(seq):
                self.commands.emit(action)
                return
        if event.key() in (Qt.Key_Left, Qt.Key_Right) and self.steps:
            self.selected.emit(
                max(
                    0,
                    min(len(self.steps) - 1, self.current + (1 if event.key() == Qt.Key_Right else -1)),
                )
            )
        elif event.key() in (Qt.Key_Return, Qt.Key_Enter):
            self.replace.emit()
        else:
            super().keyPressEvent(event)

    def paintEvent(self, event):
        p = QPainter(self)
        p.setRenderHint(QPainter.Antialiasing)
        for i, r in enumerate(self.rects):
            if not event.rect().intersects(r.adjusted(-18, 0, 1, 1)):
                continue
            if i and r.x() > 3:
                p.setPen(QColor(c.accent if i == self.hover else c.faint))
                p.drawText(
                    QRect(r.x() - 18, r.y(), 18, r.height()),
                    Qt.AlignCenter,
                    "+" if i == self.hover else "›",
                )
            if i == len(self.steps):
                p.setPen(QPen(QColor(c.accent if i == self.target else c.border), 1, Qt.DashLine))
                p.setBrush(QColor(c.surface))
                p.drawRoundedRect(r, 8, 8)
                p.setPen(QColor(c.accent))
                p.drawText(r, Qt.AlignCenter, "＋")
                if not self.steps:
                    p.setPen(QColor(c.muted))
                    p.drawText(
                        r.adjusted(75, 0, self.width() - 80, 0),
                        Qt.AlignVCenter,
                        "点「按键」录入单键，点「组合键」一起按下多个键",
                    )
                continue
            step = self.steps[i]
            fg, bg = c.keys, c.keys_bg
            if not step.keys:
                fg, bg = c.wait, c.wait_bg
            elif any(k in MOUSE for k in step.keys):
                fg, bg = c.mouse, c.mouse_bg
            active = i == self.playing
            selected = i == self.current or i == self.target
            p.setPen(QPen(QColor(c.accent if selected else c.border), 2 if selected else 1))
            p.setBrush(QColor(fg if active else bg))
            p.drawRoundedRect(r, 8, 8)
            p.setPen(QColor(c.on_accent if active else fg))
            font = QFont(self.font())
            font.setPixelSize(11)
            p.setFont(font)
            p.drawText(r.adjusted(9, 5, -9, 0), Qt.AlignTop, str(i + 1).zfill(2))
            if selected:
                x, y = r.left() + 34, r.top() + 13
                p.drawLine(x, y, x + 3, y + 3)
                p.drawLine(x + 3, y + 3, x + 9, y - 4)
            if step.count > 1:
                badge = f"{self.iteration}/{step.count}" if active else f"×{step.count}"
                pill = QRect(
                    r.right() - p.fontMetrics().horizontalAdvance(badge) - 18,
                    r.top() + 4,
                    p.fontMetrics().horizontalAdvance(badge) + 12,
                    18,
                )
                p.save()
                p.setPen(Qt.NoPen)
                p.setBrush(QColor(bg if active else fg))
                p.drawRoundedRect(pill, 5, 5)
                p.setPen(QColor(fg if active else c.on_accent))
                p.drawText(pill, Qt.AlignCenter, badge)
                p.restore()
            text = (
                f"{step.ms} ms"
                if not step.keys
                else f"按住 {self.hold if step.ms is None else step.ms} ms"
            )
            if step.count > 1:
                text = f"间隔 {step.gap} ms"
            elif step.after is not None:
                text = f"后隔 {step.after} ms"
            p.drawText(r.adjusted(0, 0, 0, -6), Qt.AlignBottom | Qt.AlignHCenter, text)
            font.setPixelSize(14)
            font.setBold(True)
            p.setFont(font)
            title = label(step.keys) or "等待"
            p.drawText(
                r, Qt.AlignCenter, p.fontMetrics().elidedText(title, Qt.ElideMiddle, r.width() - 10)
            )
        p.end()
