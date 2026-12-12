from PySide6.QtCore import Qt, Signal
from PySide6.QtWidgets import (
    QCheckBox,
    QDialog,
    QDialogButtonBox,
    QLineEdit,
    QMenu,
    QMessageBox,
    QPlainTextEdit,
    QSizePolicy,
    QSpinBox,
    QTextBrowser,
)

from . import __version__
from .sequence import MOUSE, VK, label, parse, timeline, tokens_of, trigger
from .storage import compile_item, options, timing
from .theme import colors as c
from .widgets import Preview, box, button, caption, rule


class Capture(QLineEdit):
    captured = Signal(str)

    def __init__(self):
        super().__init__()
        self.recording = False
        self.setPlaceholderText("例如 Alt+Q 或 X1")
        self.setClearButtonEnabled(True)

    def record(self):
        self.old = self.text()
        self.recording = True
        self.setReadOnly(True)
        self.setText("按下快捷键，Esc 取消")
        self.setFocus()

    def finish(self, value):
        self.recording = False
        self.setReadOnly(False)
        self.setText(value)
        self.captured.emit(value)

    def focusOutEvent(self, event):
        if self.recording:
            self.finish(self.old)
        super().focusOutEvent(event)

    def event(self, event):
        if self.recording and event.type() == event.Type.KeyPress:
            self.keyPressEvent(event)
            return True
        return super().event(event)

    def keyPressEvent(self, event):
        if not self.recording:
            return super().keyPressEvent(event)
        if event.key() == Qt.Key_Escape:
            self.finish(self.old)
            return
        if event.key() in (Qt.Key_Shift, Qt.Key_Control, Qt.Key_Alt, Qt.Key_Meta):
            return
        from PySide6.QtGui import QKeySequence

        key = QKeySequence(event.key()).toString().lower()
        key = {
            "pgdown": "pagedown",
            "pgup": "pageup",
            "pgdn": "pagedown",
            "del": "delete",
            "ins": "insert",
            "return": "enter",
            "space": "space",
            chr(96): "grave",
        }.get(key, key)
        if event.modifiers() & Qt.KeypadModifier and key.isdigit():
            key = "num" + key
        if key not in VK:
            self.setText("未识别，请换键或按 Esc")
            return
        mods = [
            name
            for flag, name in (
                (Qt.ControlModifier, "ctrl"),
                (Qt.AltModifier, "alt"),
                (Qt.ShiftModifier, "shift"),
                (Qt.MetaModifier, "win"),
            )
            if event.modifiers() & flag
        ]
        self.finish(label(mods + [key]))


def capture_row(field):
    row = box(gap=6)
    row.addWidget(field, 1)
    row.addWidget(button("录入", field.record, "", "keys", "按一次键盘快捷键"))
    return row


def help_dialog(parent):
    dialog = QDialog(parent)
    dialog.setWindowTitle("使用指南")
    dialog.resize(620, 570)
    layout = box(dialog, True, 12, 22)
    layout.addWidget(caption("快速上手", "title"))
    dialog.setAttribute(Qt.WA_DeleteOnClose)
    browser = QTextBrowser()
    browser.setOpenExternalLinks(True)
    browser.setStyleSheet("border:none;")
    browser.setHtml(
        """
    <style>p,li {line-height:145%;} h3 {color:#CAFA62;} b {color:#CEFA7B;}</style>
    <p>添加宏，填入触发键 <b>Alt+Q</b> 和动作 <b>W 等待200ms E</b>。
    点击模拟播放检查顺序，保存后开始监听。在空白记事本按下并松开 Alt+Q，观察输入。
    测试前切到英文输入法。</p>
    <h3>每一步用空格分开</h3>
    <p><b>上 下 Z</b>　连续按三个键。方向键也可写 Up Down Left Right。<br>
    <b>A A+W W+D</b>　先按 A，再按两组组合键。用 + 同时按下。<br>
    <b>U@200ms</b>　按住 U 200 毫秒，松开后立即进入下一步。<br>
    <b>等待700ms</b>　额外等待 700 毫秒。也兼容旧版 &#96;700 和空700ms。<br>
    <b>鼠标右键 X1 X2</b>　点击右键、侧后、侧前，沿用默认按住时长。<br>
    <b>lp52 rp20 x150</b>　左键 52、右键 20、侧后键 50 毫秒。<br>
    <b>Ctrl+鼠标左键</b>　可用于触发，也可作为一个动作。</p>
    <h3>时间怎么看</h3>
    <p>卡片上方是开始时刻，下方是按住或等待时长。普通按键从按下到下一步默认间隔 80 ms，
    含按住的 10 ms。若按住更久，会先松开。按默认设置，W 等待200ms E 在第 280 ms 按下 E。
    直接写 W@10ms 等待200ms E 则在第 210 ms 按下 E。</p>
    <h3>监听与停止</h3>
    <p>触发键会传给前台程序。请避开已有快捷键。组合中先按修饰键，再按主键，
    松开修饰键后才执行。按住不会连发，执行中忽略新触发。
    切换窗口会取消当前动作，<b>F12</b> 停止监听。建议在设置中限制前台进程。
    启用托盘后点 × 隐藏窗口，右键托盘图标可退出。</p>
    <p>常用键包括 Space、Enter、Tab、Esc、Backspace、Delete、Home、End、PageUp、PageDown、
    F1–F24、Num0–Num9。F12 不能用于触发。大小写无关，输入大写字母请用 Shift+A。</p>
    <p><a href="https://github.com/intmian/quick_skill/issues">反馈问题</a></p>
    """.replace("#CAFA62", c.accent).replace("#CEFA7B", c.keys)
    )
    layout.addWidget(browser)
    close = QDialogButtonBox(QDialogButtonBox.Close)
    close.button(QDialogButtonBox.Close).setText("知道了")
    close.rejected.connect(dialog.reject)
    layout.addWidget(close)
    dialog.exec()


class Editor(QDialog):
    def __init__(self, parent, items, settings, index=None, copy=False):
        super().__init__(parent)
        self.settings = settings
        self.others = [item for i, item in enumerate(items) if copy or i != index]
        self.original = items[index] if index is not None else {}
        title = "复制宏" if copy else "编辑宏" if self.original else "添加宏"
        self.setWindowTitle(title)
        self.resize(620, 469)
        layout = box(self, True, 7, 16)
        header = box()
        header.addWidget(caption(title, "title"))
        header.addStretch()
        header.addWidget(button("填写帮助", lambda: help_dialog(self), "link", "help"))
        layout.addLayout(header)
        names = box(gap=18)
        left = box(vertical=True, gap=6)
        left.addWidget(caption("触发键", "heading"))
        self.hotkey = Capture()
        trigger_row = capture_row(self.hotkey)
        mouse = button("鼠标")
        menu = QMenu(mouse)
        for value in MOUSE.values():
            menu.addAction(value, lambda checked=False, v=value: self.hotkey.setText(v))
        mouse.setMenu(menu)
        trigger_row.addWidget(mouse)
        left.addLayout(trigger_row)
        names.addLayout(left, 3)
        right = box(vertical=True, gap=6)
        right.addWidget(caption("名称", "heading"))
        self.name = QLineEdit(self.original.get("name", ""))
        self.name.setPlaceholderText("选填，方便查找")
        right.addWidget(self.name)
        names.addLayout(right, 2)
        layout.addLayout(names)
        line = box()
        line.addWidget(caption("按键序列", "heading"))
        line.addWidget(caption("空格分步，+ 同时按下", "muted"))
        line.addStretch()
        line.addWidget(button("填入示例", self.example, "link"))
        layout.addLayout(line)
        self.sequence = QPlainTextEdit()
        self.sequence.setTabChangesFocus(True)
        self.sequence.setMinimumHeight(56)
        self.sequence.setPlaceholderText("例如  上 下 Z 等待700ms U@200ms")
        layout.addWidget(self.sequence, 1)
        tools = box(gap=6)
        for key, token in zip("←↑↓→", ("左", "上", "下", "右")):
            tools.addWidget(
                button(key, lambda checked=False, t=token: self.insert(t), tip=token + "方向键")
            )
        mouse = button("鼠标动作")
        menu = QMenu(mouse)
        for value in MOUSE.values():
            menu.addAction(value, lambda checked=False, v=value: self.insert(v))
        mouse.setMenu(menu)
        tools.addWidget(mouse)
        tools.addStretch()
        self.ms = QSpinBox()
        self.ms.setButtonSymbols(QSpinBox.NoButtons)
        self.ms.setRange(1, 60000)
        self.ms.setSuffix(" ms")
        self.ms.setValue(200)
        tools.addWidget(self.ms)
        tools.addWidget(button("插入等待", lambda: self.insert(f"等待{self.ms.value()}ms")))
        tools.addWidget(button("设为长按", self.hold, tip="修改光标所在按键的按住时长"))
        layout.addLayout(tools)
        self.error = caption("", "error")
        self.error.setWordWrap(True)
        self.error.setSizePolicy(QSizePolicy.Ignored, QSizePolicy.Preferred)
        layout.addWidget(self.error)
        self.preview = Preview()
        self.preview.strip.setCursor(Qt.PointingHandCursor)
        self.preview.strip.setToolTip("点击动作，选中上面的对应文字")
        self.preview.strip.clicked.connect(self.select_step)
        layout.addWidget(self.preview)
        footer = box()
        footer.addWidget(caption("模拟播放不会发送按键", "muted"))
        footer.addStretch()
        footer.addWidget(button("取消", self.reject))
        self.save = button("保存宏", self.accept, "primary")
        self.save.setDefault(True)
        footer.addWidget(self.save)
        layout.addLayout(footer)
        if not copy:
            self.hotkey.setText(self.original.get("trigger_key", ""))
        self.sequence.setPlainText(" ".join(self.original.get("sequence", [])))
        self.sequence.moveCursor(self.sequence.textCursor().MoveOperation.End)
        self.hotkey.textChanged.connect(self.refresh)
        self.sequence.textChanged.connect(self.refresh)
        self.refresh()
        self.hotkey.setFocus()

    def example(self):
        if (
            self.sequence.toPlainText().strip()
            and QMessageBox.question(self, "填入示例", "替换当前按键序列？") != QMessageBox.Yes
        ):
            return
        if not self.hotkey.text():
            self.hotkey.setText("Alt+Q")
        self.sequence.setPlainText("W 等待200ms E")
        self.sequence.moveCursor(self.sequence.textCursor().MoveOperation.End)

    def insert(self, token):
        cursor = self.sequence.textCursor()
        text = self.sequence.toPlainText()
        pos = cursor.selectionStart()
        prefix = " " if pos and not text[pos - 1].isspace() and text[pos - 1] != "+" else ""
        cursor.insertText(prefix + token + " ")
        self.sequence.setTextCursor(cursor)
        self.sequence.setFocus()

    def select_step(self, index):
        match = list(tokens_of(self.sequence.toPlainText()))[index]
        cursor = self.sequence.textCursor()
        cursor.setPosition(match.start())
        cursor.setPosition(match.end(), cursor.MoveMode.KeepAnchor)
        self.sequence.setTextCursor(cursor)
        self.sequence.setFocus()

    def hold(self):
        text = self.sequence.toPlainText()
        cursor = self.sequence.textCursor()
        pos = cursor.selectionStart()
        match = None
        for token in tokens_of(text):
            if token.start() > pos:
                break
            match = token
        try:
            if not match:
                raise ValueError
            step = parse(match.group())[0]
        except ValueError:
            self.error.setText("请先把光标移到要长按的键上")
            return
        cursor.setPosition(match.start())
        cursor.setPosition(match.end(), cursor.MoveMode.KeepAnchor)
        cursor.insertText(f"{label(step.keys)}@{self.ms.value()}ms")
        self.sequence.setTextCursor(cursor)
        self.sequence.setFocus()

    def refresh(self):
        raw = self.hotkey.text().strip()
        text = self.sequence.toPlainText().strip()
        self.save.setEnabled(False)
        self.error.setObjectName("error")
        self.error.style().unpolish(self.error)
        self.error.style().polish(self.error)
        self.error.clear()
        try:
            steps = parse(text)
        except ValueError as exc:
            if text:
                self.error.setText(str(exc)[:150])
            self.preview.load(())
            return
        t = timing(self.settings)
        self.preview.load(timeline(steps, t), t.jitter)
        try:
            if not raw:
                raise ValueError("请填写触发键")
            keys = trigger(raw)
            self.item = {**self.original, "trigger_key": "+".join(keys), "sequence": text.split()}
            compile_item(self.item, self.others, self.settings["toggle"])
        except ValueError as exc:
            self.error.setText(str(exc)[:150])
            return
        self.save.setEnabled(True)
        self.error.setObjectName("muted")
        self.error.setText("点下方动作可选中对应文字，再修改时长或替换按键")
        self.error.style().unpolish(self.error)
        self.error.style().polish(self.error)

    def accept(self):
        self.refresh()
        if self.save.isEnabled():
            self.item["name"] = self.name.text().strip()
            super().accept()


class Settings(QDialog):
    def __init__(self, parent, values, check):
        super().__init__(parent)
        self.values = values
        self.setWindowTitle("设置")
        self.resize(480, 460)
        layout = box(self, True, 10, 18)
        layout.addWidget(caption("设置", "title"))
        times = box()
        t = timing(values)
        self.interval = QSpinBox()
        self.hold = QSpinBox()
        for title, spin, value in [
            ("按下间隔", self.interval, t.interval),
            ("默认按住", self.hold, t.hold),
        ]:
            spin.setButtonSymbols(QSpinBox.NoButtons)
            spin.setRange(0, 60000)
            spin.setValue(value)
            spin.setSuffix(" ms")
            times.addWidget(caption(title))
            times.addWidget(spin, 1)
        layout.addLayout(times)
        layout.addWidget(caption("按下间隔包含按住时间。指定长按时，松开即进入下一步。", "muted"))
        self.jitter = QCheckBox("沿用旧版的随机时间浮动")
        self.jitter.setChecked(values["jitter"])
        layout.addWidget(self.jitter)
        layout.addWidget(rule())
        row = box()
        row.addWidget(caption("监听开关"))
        self.toggle = Capture()
        self.toggle.setText(values["toggle"])
        self.toggle.setPlaceholderText("留空关闭，例如 F8")
        row.addLayout(capture_row(self.toggle))
        layout.addLayout(row)
        layout.addWidget(caption("设置后即使停止也会监听开关键。F12 始终用于停止。", "muted"))
        row = box()
        row.addWidget(caption("前台限制"))
        self.target = QLineEdit(values["target"])
        self.target.setPlaceholderText("例如 notepad.exe，留空允许所有窗口")
        row.addWidget(self.target)
        layout.addLayout(row)
        self.tray = QCheckBox("关闭窗口时收起到系统托盘，保持当前监听状态")
        self.tray.setChecked(values["tray"])
        layout.addWidget(self.tray)
        self.updates = QCheckBox("启动时在 GitHub 检查新版本")
        self.updates.setChecked(values["updates"])
        layout.addWidget(self.updates)
        row = box()
        row.addWidget(caption("Quick Skill  " + __version__, "muted"))
        row.addWidget(button("检查更新", check, "link"))
        row.addStretch()
        layout.addLayout(row)
        layout.addStretch()
        footer = box()
        footer.addStretch()
        footer.addWidget(button("取消", self.reject))
        footer.addWidget(button("保存设置", self.accept, "primary"))
        layout.addLayout(footer)

    def accept(self):
        try:
            raw = self.toggle.text().strip()
            new = options(
                {
                    **self.values,
                    "key_interval": self.interval.value() / 1000,
                    "key_up_interval": self.hold.value() / 1000,
                    "jitter": self.jitter.isChecked(),
                    "target": self.target.text().strip(),
                    "toggle": "+".join(trigger(raw)) if raw else "",
                    "tray": self.tray.isChecked(),
                    "updates": self.updates.isChecked(),
                }
            )
            self.parent().apply_settings(new)
        except (ValueError, OSError) as exc:
            QMessageBox.warning(self, "无法保存设置", str(exc))
            return
        super().accept()
