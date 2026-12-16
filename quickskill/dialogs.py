from dataclasses import asdict, dataclass, replace

from PySide6.QtCore import QSize, Qt, QTimer, Signal
from PySide6.QtGui import QCursor, QKeySequence
from PySide6.QtWidgets import (
    QCheckBox,
    QDialog,
    QDialogButtonBox,
    QFrame,
    QLineEdit,
    QListWidget,
    QMenu,
    QMessageBox,
    QScrollArea,
    QSizePolicy,
    QSpinBox,
    QTextBrowser,
)

from . import __version__
from .cards import Cards, Percentages, Recorder, key_name, modifiers, spin
from .sequence import (
    MAX_REPEAT,
    MAX_STEPS,
    MOUSE,
    VK,
    Macro,
    Plan,
    Step,
    chord,
    label,
    parse,
    trigger,
)
from .storage import (
    action_tokens,
    compile_macro,
    decode_action,
    encode_action,
    macro_options,
    options,
    timing,
    validate_trigger,
)
from .theme import colors as c
from .widgets import ChoiceBox, Preview, box, button, caption, rule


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
        key = key_name(event)
        if key not in VK:
            self.setText("未识别，请换键或按 Esc")
            return
        self.finish(label(modifiers(event) + [key]))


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
    <p>添加宏，填入触发键 <b>Alt+Q</b>，点「填入示例」和「模拟播放」检查顺序。保存后开始监听，在记事本按下并松开 Alt+Q。测试前切到英文输入法。</p>
    <h3>编排动作</h3>
    <p>点「按键」后按一次键。点「组合键」后一起按下 Q 和 W，松开生成一张 Q+W 卡片。点「连续录入」可依次输入多个动作，包括 Ctrl+C 等快捷键。Esc 或失焦结束录入。Esc 本身和键鼠组合可以用「选键」添加。</p>
    <p>拖动排序，双击换键，右键插入或拆分。选中卡片后可用 Ctrl+C / Ctrl+V、Delete，Ctrl+Z 撤销，Ctrl+Y 重做。</p>
    <h3>重复和时间</h3>
    <p>选中卡片设置执行次数（含首次），次间隔从松开到下次按下。整条宏按轮执行，轮间隔只在两轮之间等待。点「展开执行顺序」查看每次按下的基准时间。模拟播放不会发送输入。</p>
    <p>「本宏时间」默认跟随全局，选择「本宏自定义」后可设置按下间隔和默认按住。普通按键的按下间隔默认 80 ms，包含 10 ms 按住时间。直接改卡片的「按住时长」后，最后一次松开即进入下一步。点「恢复默认」可重新使用本宏时间。拆分后的「后间隔」保留原动作的次间隔。</p>
    <p>时间浮动默认关闭，可跟随全局、始终关闭或为本宏独立设置，0% 表示固定。</p>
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


@dataclass(frozen=True)
class InvalidStep(Step):
    problem: str = ""


class Editor(QDialog):
    clipboard = None

    def __init__(self, parent, items, settings, index=None, copy=False):
        super().__init__(parent)
        self.settings = settings
        self.default = timing(settings)
        self.others = [item for i, item in enumerate(items) if copy or i != index]
        self.original = items[index] if index is not None else {}
        self.history = []
        self.future = []
        self.loading = True
        self.replacing = False
        self.insertion = None
        self.issue = ""
        try:
            self.macro = macro_options(self.original)
        except ValueError as exc:
            self.macro = Macro(())
            self.issue = f"{exc}，请重新设置执行参数"
        try:
            actions = action_tokens(self.original.get("sequence", []))
        except ValueError as exc:
            actions = [str(exc)]
        steps = []
        for action in actions:
            try:
                steps.append(decode_action(action))
            except ValueError as exc:
                steps.append(InvalidStep(("待修复",), problem=str(exc)))
        self.macro = replace(self.macro, steps=tuple(steps))
        self.index = len(steps) - 1
        title = "复制宏" if copy else "编辑宏" if self.original else "添加宏"
        self.setWindowTitle(title)
        self.resize(740, 540)
        layout = box(self, True, 9, 16)
        header = box()
        header.addWidget(caption(title, "title"))
        self.trigger_error = caption("", "error")
        self.trigger_error.setSizePolicy(QSizePolicy.Ignored, QSizePolicy.Preferred)
        header.addWidget(self.trigger_error, 1)
        header.addWidget(button("填入示例", self.example, "link"))
        header.addWidget(button("使用指南", lambda: help_dialog(self), "link", "help"))
        layout.addLayout(header)
        fields = box(gap=7)
        fields.addWidget(caption("触发键", "heading"))
        self.hotkey = Capture()
        if not copy:
            self.hotkey.setText(self.original.get("trigger_key", ""))
        fields.addLayout(capture_row(self.hotkey), 3)
        mouse = button("鼠标")
        menu = QMenu(mouse)
        for name in MOUSE.values():
            menu.addAction(name, lambda checked=False, v=name: self.hotkey.setText(v))
        mouse.setMenu(menu)
        fields.addWidget(mouse)
        fields.addSpacing(9)
        fields.addWidget(caption("名称", "heading"))
        self.name = QLineEdit(self.original.get("name", ""))
        self.name.setPlaceholderText("选填")
        fields.addWidget(self.name, 2)
        layout.addLayout(fields)
        layout.addWidget(rule())
        tools = box(gap=5)
        self.heading = caption("动作序列", "heading")
        tools.addWidget(self.heading)
        tools.addStretch()
        self.undo = button(
            "撤销", lambda: self.restore(self.history, self.future), "flat", tip="撤销 Ctrl+Z"
        )
        self.redo = button(
            "重做", lambda: self.restore(self.future, self.history), "flat", tip="重做 Ctrl+Y"
        )
        self.record = Recorder()
        self.record.captured.connect(self.capture)
        self.record.changed.connect(self.record_state)
        self.record.warning.connect(self.warn)
        self.record.pending_text.connect(self.heading.setText)
        self.add_button = button(
            "按键",
            lambda: self.begin_insert(len(self.macro.steps), "key"),
            "",
            "plus",
            "按一次键，追加一个动作",
        )
        self.combo_button = button(
            "组合键",
            lambda: self.begin_insert(len(self.macro.steps), "combo"),
            "",
            "plus",
            "一起按下多个键，松开后生成一张卡片",
        )
        self.mouse_button = button("鼠标", symbol="mouse")
        mouse_menu = QMenu(self.mouse_button)
        for key, title in MOUSE.items():
            mouse_menu.addAction(
                title, lambda checked=False, k=key: self.edit(len(self.macro.steps), 0, Step((k,)))
            )
        self.mouse_button.setMenu(mouse_menu)
        self.wait_button = button("等待", lambda: self.add_wait(len(self.macro.steps)), symbol="clock")
        pick = button(
            "选键",
            lambda: self.pick(len(self.macro.steps)),
            "flat",
            tip="手动选择 Esc、特殊键或键鼠组合",
        )
        for b in (
            self.undo,
            self.redo,
            self.add_button,
            self.combo_button,
            self.mouse_button,
            self.wait_button,
            pick,
            self.record,
        ):
            tools.addWidget(b)
        self.edit_tools = (self.add_button, self.combo_button, self.mouse_button, self.wait_button, pick)
        layout.addLayout(tools)
        self.scroll = QScrollArea()
        self.scroll.setMinimumHeight(93)
        self.scroll.setSizePolicy(QSizePolicy.Ignored, QSizePolicy.Expanding)
        self.scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        self.scroll.setFrameShape(QFrame.NoFrame)
        self.cards = Cards(self.scroll)
        self.cards.selected.connect(self.select)
        self.cards.replace.connect(self.replace_key)
        self.cards.moved.connect(self.move)
        self.cards.insert.connect(self.add_menu)
        self.cards.commands.connect(self.command)
        self.cards.menu.connect(self.context_menu)
        layout.addWidget(self.scroll, 1)
        self.build_panel(layout)
        layout.addWidget(rule())
        defaults = box(gap=7)
        defaults.addWidget(caption("本宏时间", "heading"))
        self.time_mode = ChoiceBox(["跟随全局", "本宏自定义"])
        defaults.addWidget(self.time_mode)
        self.time_fields = QFrame()
        custom = box(self.time_fields, gap=7)
        self.interval = spin()
        self.hold = spin()
        self.interval.setToolTip("普通动作从本次按下到下一步开始的时间，包含按住时长")
        self.hold.setToolTip("本宏所有未单独指定时长的按键与鼠标动作")
        for title, control in (("按下间隔", self.interval), ("默认按住", self.hold)):
            custom.addWidget(caption(title))
            custom.addWidget(control)
        defaults.addWidget(self.time_fields)
        defaults.addStretch()
        layout.addLayout(defaults)
        self.time_mode.currentIndexChanged.connect(self.change_time_mode)
        self.interval.valueChanged.connect(lambda v: self.override_time("interval", v))
        self.hold.valueChanged.connect(lambda v: self.override_time("hold", v))
        row = box(gap=7)
        row.addWidget(caption("整条宏", "heading"))
        self.rounds = spin(MAX_REPEAT, 1, " 轮")
        self.round_gap = spin()
        self.round_gap_label = caption("轮间隔")
        row.addWidget(self.rounds)
        row.addWidget(self.round_gap_label)
        row.addWidget(self.round_gap)
        row.addStretch()
        row.addWidget(caption("时间浮动"))
        self.mode = ChoiceBox(
            ["跟随全局（" + ("开" if self.default.jitter else "关") + "）", "始终关闭", "本宏自定义"]
        )
        row.addWidget(self.mode)
        layout.addLayout(row)
        self.rates = Percentages()
        layout.addWidget(self.rates)
        self.preview = Preview(collapsible=True)
        self.preview.progress.connect(self.cards.progress)
        self.preview.strip.clicked.connect(self.select_event)
        layout.addWidget(self.preview)
        footer = box(gap=6)
        self.error = caption("", "muted")
        self.error.setWordWrap(True)
        self.error.setSizePolicy(QSizePolicy.Ignored, QSizePolicy.Preferred)
        footer.addWidget(self.error, 1)
        footer.addWidget(button("取消", self.reject))
        self.save = button("保存宏", self.accept, "primary")
        footer.addWidget(self.save)
        layout.addLayout(footer)
        self.hotkey.textChanged.connect(self.validate)
        self.rounds.valueChanged.connect(self.options_changed)
        self.round_gap.valueChanged.connect(self.options_changed)
        self.rates.changed.connect(self.options_changed)
        self.mode.currentIndexChanged.connect(self.options_changed)
        self.render()
        if self.issue:
            self.warn(self.issue)
        self.hotkey.setFocus()

    def build_panel(self, layout):
        self.panel = QFrame()
        self.panel.setObjectName("properties")
        panel = box(self.panel, True, 6, 10)
        bar = box(gap=4)
        self.title = caption("", "heading")
        self.title.setSizePolicy(QSizePolicy.Ignored, QSizePolicy.Preferred)
        bar.addWidget(self.title, 1)
        self.split_button = button("拆分", self.split, "flat")
        self.change_key = button("换键", self.replace_key, "flat")
        for b in (
            self.split_button,
            self.change_key,
            button("插入", lambda: self.add_menu(self.index + 1), "flat"),
            button("复制", lambda: self.command("duplicate"), "flat", "copy"),
            button("删除", lambda: self.command("delete"), "flat", "trash"),
        ):
            bar.addWidget(b)
        panel.addLayout(bar)
        row = box(gap=6)
        self.hold_label = caption("按住时长")
        self.reset_hold = button(
            "恢复默认", lambda: self.update_current(replace(self.current, ms=None)), "link"
        )
        self.hold_hint = caption("", "muted")
        self.hold_hint.setSizePolicy(QSizePolicy.Ignored, QSizePolicy.Preferred)
        bar.insertWidget(1, self.hold_hint, 2)
        self.ms = spin()
        self.count = spin(MAX_REPEAT, 1, " 次")
        self.gap = spin()
        self.wait_label = caption("等待")
        self.count_label = caption("执行")
        self.gap_label = caption("次间隔")
        self.after = spin()
        self.after_label = caption("后间隔")
        for w in (
            self.wait_label,
            self.hold_label,
            self.ms,
            self.reset_hold,
            self.count_label,
            self.count,
            self.gap_label,
            self.gap,
            self.after_label,
            self.after,
        ):
            row.addWidget(w)
        row.addStretch()
        panel.addLayout(row)
        layout.addWidget(self.panel)
        self.ms.setToolTip("直接修改可单独设置此动作的时长。自定义时松开即进入下一步。")
        for spinbox in (self.ms, self.count, self.gap, self.after):
            spinbox.valueChanged.connect(self.properties_changed)
        self.gap.setToolTip("本次松开到下一次按下的时间")
        self.after.setToolTip("拆分后保留的间隔，从松开到下张卡片开始")

    @property
    def current(self):
        return self.macro.steps[self.index] if self.index >= 0 else None

    def warn(self, text):
        self.error.setStyleSheet(f"color:{c.error}")
        self.error.setText(text)

    def select(self, index):
        self.index = index
        self.cards.current = index
        self.cards.update()
        self.cards.reveal(index)
        self.sync_panel()
        self.validate()

    def select_event(self, i):
        self.select(self.preview.strip.slots[i].index)

    def sync_panel(self):
        self.loading = True
        s = self.current
        self.panel.setVisible(s is not None)
        if s is not None:
            self.title.setText(f"第 {self.index + 1} 步 · " + (label(s.keys) or "等待"))
            self.title.setToolTip(self.title.text())
            wait = not s.keys
            self.wait_label.setVisible(wait)
            self.hold_label.setVisible(not wait)
            self.reset_hold.setVisible(not wait and s.ms is not None)
            timing = self.macro.timing(self.default)
            hint = f"沿用默认 · 按下间隔 {max(timing.interval, timing.hold)} ms"
            if s.ms is not None:
                hint = "自定义 · 松开即进入下一步"
            if s.count > 1:
                hint = "每次松开后等待次间隔" if s.ms is None else "自定义 · 最后松开即进入下一步"
            if s.after is not None:
                hint = f"松开后等待 {s.after} ms"
            self.hold_hint.setText("" if wait else hint)
            self.ms.setMinimum(
                0 if wait or len(s.keys) == 1 and s.keys[0] in MOUSE or s.ms is None else 1
            )
            self.ms.setValue(timing.hold if s.ms is None else s.ms)
            self.count.setValue(s.count)
            self.gap.setValue(s.gap)
            self.after.setValue(s.after or 0)
            for w in (self.count_label, self.count, self.change_key):
                w.setVisible(not wait)
            for w in (self.gap_label, self.gap, self.split_button):
                w.setVisible(s.count > 1)
            self.after.setVisible(s.after is not None)
            self.after_label.setVisible(s.after is not None)
        self.loading = False

    def properties_changed(self):
        if self.loading or self.current is None:
            return
        s = self.current
        ms = self.ms.value() if self.sender() is self.ms else s.ms
        if ms == 0 and s.keys and (len(s.keys) > 1 or s.keys[0] not in MOUSE):
            ms = 1
        self.update_current(
            replace(
                s,
                ms=ms,
                count=self.count.value(),
                gap=self.gap.value(),
                after=self.after.value() if s.after is not None else None,
            )
        )

    def change_time_mode(self, custom):
        if self.loading:
            return
        timing = self.macro.timing(self.default)
        self.commit(
            replace(
                self.macro,
                interval=timing.interval if custom else None,
                hold=timing.hold if custom else None,
            ),
            self.index,
        )

    def override_time(self, field, value):
        if not self.loading:
            self.commit(replace(self.macro, **{field: value}), self.index)

    def options_changed(self):
        if not self.loading:
            self.commit(
                replace(
                    self.macro,
                    rounds=self.rounds.value(),
                    gap=self.round_gap.value(),
                    mode=("inherit", "off", "custom")[self.mode.currentIndex()],
                    amounts=self.rates.value(),
                ),
                self.index,
            )

    def commit(self, macro, index):
        if macro == self.macro:
            return
        if len(macro.steps) > MAX_STEPS and len(macro.steps) >= len(self.macro.steps):
            self.record.stop()
            self.warn(f"最多 {MAX_STEPS} 张卡片，无法继续添加或拆分")
            return
        self.history.append((self.macro, self.index))
        self.history = self.history[-100:]
        self.future.clear()
        self.macro, self.index = macro, index
        self.render()

    def restore(self, source, dest):
        if source:
            dest.append((self.macro, self.index))
            self.macro, self.index = source.pop()
            self.render()

    def edit(self, start, remove, *steps):
        new = self.macro.steps[:start] + steps + self.macro.steps[start + remove :]
        self.commit(replace(self.macro, steps=new), min(len(new) - 1, start + max(0, len(steps) - 1)))

    def update_current(self, step):
        self.edit(self.index, 1, step)

    def move(self, src, dst):
        steps = list(self.macro.steps)
        steps.insert(dst, steps.pop(src))
        self.commit(replace(self.macro, steps=tuple(steps)), dst)

    def split(self):
        if self.current and self.current.count > 1:
            self.edit(self.index, 1, *self.current.split())

    def command(self, action):
        s = self.current
        if action == "paste" and Editor.clipboard:
            self.edit(self.index + 1, 0, Editor.clipboard)
        elif s:
            if action == "delete":
                self.edit(self.index, 1)
            elif action == "copy":
                Editor.clipboard = s
            elif action == "duplicate":
                self.edit(self.index + 1, 0, s)
            elif action == "count":
                self.count.setFocus()
                self.count.selectAll()

    def keyPressEvent(self, event):
        if event.matches(QKeySequence.Undo):
            self.undo.click()
        elif (
            event.matches(QKeySequence.Redo)
            or event.key() == Qt.Key_Y
            and event.modifiers() == Qt.ControlModifier
        ):
            self.redo.click()
        else:
            super().keyPressEvent(event)

    def context_menu(self, index, pos):
        menu = QMenu(self)
        menu.addAction("在前面插入", lambda: self.add_menu(index))
        menu.addAction("在后面插入", lambda: self.add_menu(index + 1))
        menu.addAction("修改动作", lambda: QTimer.singleShot(0, self, self.replace_key))
        menu.addAction("拆分重复动作", self.split).setEnabled(self.current.count > 1)
        menu.addSeparator()
        for title, cmd in (
            ("复制动作   Ctrl+C", "copy"),
            ("粘贴   Ctrl+V", "paste"),
            ("创建副本", "duplicate"),
            ("删除   Del", "delete"),
        ):
            menu.addAction(title, lambda checked=False, k=cmd: self.command(k)).setEnabled(
                cmd != "paste" or Editor.clipboard is not None
            )
        menu.exec(pos)
        menu.deleteLater()

    def add_menu(self, index):
        menu = QMenu(self)
        modes = {
            menu.addAction("按键"): "key",
            menu.addAction("组合键"): "combo",
            menu.addAction("连续录入"): "continuous",
        }
        choose = menu.addAction("手动选键")
        sub = menu.addMenu("鼠标动作")
        for k, title in MOUSE.items():
            sub.addAction(title, lambda checked=False, key=k: self.edit(index, 0, Step((key,))))
        menu.addAction("等待", lambda: self.add_wait(index))
        action = menu.exec(QCursor.pos())
        menu.deleteLater()
        if action in modes:
            # Let the popup restore focus before arming the recorder.
            mode = modes[action]
            QTimer.singleShot(0, self, lambda: self.begin_insert(index, mode))
        elif action == choose:
            self.pick(index)

    def pick(self, index, replace_existing=False):
        dialog = QDialog(self)
        dialog.setWindowTitle("选择按键或组合")
        layout = box(dialog, True, 10, 14)
        layout.addWidget(caption("依次点选同一组合的键，最多 6 个。", "muted"))
        result = caption("", "heading")
        layout.addWidget(result)
        choices = QListWidget()
        choices.setViewMode(QListWidget.IconMode)
        choices.setMovement(QListWidget.Static)
        choices.setResizeMode(QListWidget.Adjust)
        choices.setGridSize(QSize(90, 32))
        keys = tuple(MOUSE) + tuple(VK)
        choices.addItems([label((k,)) for k in keys])
        layout.addWidget(choices)
        selected = []
        done = button("确定", dialog.accept, "primary")
        done.setEnabled(False)

        def choose(item):
            k = keys[choices.row(item)]
            if k in selected:
                selected.remove(k)
            elif len(selected) < 6:
                selected.append(k)
            result.setText(label(selected))
            done.setEnabled(bool(selected))

        choices.itemClicked.connect(choose)
        layout.addWidget(done)
        dialog.resize(520, 400)
        if dialog.exec():
            combo = chord(label(selected))
            if replace_existing:
                self.swap_keys(combo)
            else:
                self.edit(index, 0, Step(combo))
        dialog.deleteLater()

    def add_wait(self, index):
        self.edit(index, 0, Step((), 200))
        self.ms.setFocus()
        self.ms.selectAll()

    def begin_insert(self, index, mode="continuous"):
        self.insertion = index
        self.replacing = False
        self.record.start(mode)

    def replace_key(self):
        if not self.current:
            return
        if not self.current.keys:
            self.ms.setFocus()
            self.ms.selectAll()
        elif any(k in MOUSE for k in self.current.keys):
            self.pick(self.index, True)
        else:
            self.replacing = True
            self.record.start("replace")

    def swap_keys(self, keys):
        s = self.current
        if isinstance(s, InvalidStep):
            self.update_current(Step(keys))
        else:
            ms = 1 if s.ms == 0 and (len(keys) > 1 or keys[0] not in MOUSE) else s.ms
            self.update_current(replace(s, keys=keys, ms=ms))

    def record_state(self, on):
        for tool in self.edit_tools:
            tool.setVisible(not on)
        if on:
            self.preview.stop()
            if not self.replacing and self.insertion is None:
                self.insertion = self.index + 1
        else:
            self.insertion = None
            self.replacing = False
        self.validate()

    def capture(self, keys):
        if self.replacing:
            self.swap_keys(keys)
            self.record.stop()
        else:
            pos = self.insertion
            self.edit(pos, 0, Step(keys))
            if self.record.mode != "continuous":
                self.record.stop()
            elif self.record.recording:
                self.insertion = pos + 1

    def example(self):
        if (
            self.macro.steps
            and QMessageBox.question(self, "填入示例", "替换当前动作序列？") != QMessageBox.Yes
        ):
            return
        if not self.hotkey.text():
            self.hotkey.setText("Alt+Q")
        self.commit(replace(self.macro, steps=parse("W 等待200ms E")), 2)

    def render(self):
        self.loading = True
        m = self.macro
        self.heading.setText(f"动作序列 · {len(m.steps)}")
        self.undo.setEnabled(bool(self.history))
        self.redo.setEnabled(bool(self.future))
        self.rounds.setValue(m.rounds)
        self.round_gap.setValue(m.gap)
        self.round_gap.setVisible(m.rounds > 1)
        self.round_gap_label.setVisible(m.rounds > 1)
        self.mode.setCurrentIndex(("inherit", "off", "custom").index(m.mode))
        self.rates.load(m.amounts)
        self.rates.setVisible(m.mode == "custom")
        effective = m.timing(self.default)
        self.interval.setValue(effective.interval)
        self.hold.setValue(effective.hold)
        overridden = m.interval is not None or m.hold is not None
        self.time_mode.setCurrentIndex(int(overridden))
        self.time_fields.setVisible(overridden)
        self.time_mode.setToolTip(
            f"全局按下间隔 {self.default.interval} ms，默认按住 {self.default.hold} ms"
        )
        self.cards.load(m.steps, self.index, effective.hold)
        self.sync_panel()
        valid = any(s.keys for s in m.steps) and not any(isinstance(s, InvalidStep) for s in m.steps)
        self.preview.load(Plan(m, self.default) if valid else None)
        self.validate()

    def validate(self):
        self.save.setEnabled(False)
        self.error.setStyleSheet("")
        raw = self.hotkey.text().strip()
        problem = ""
        keys = ()
        if not self.hotkey.recording:
            try:
                if not raw:
                    raise ValueError("请填写触发键")
                keys = validate_trigger(raw, self.others, self.settings["toggle"])
            except ValueError as exc:
                problem = str(exc)[:80]
        self.trigger_error.setText(problem)
        self.trigger_error.setToolTip(problem)
        self.hotkey.setStyleSheet(f"border:1px solid {c.error};" if problem else "")
        self.heading.setText(f"动作序列 · {len(self.macro.steps)}")
        self.heading.setStyleSheet("")
        if self.record.recording:
            self.heading.setText(
                {
                    "replace": "按下新键或组合键",
                    "key": "请按一个键",
                    "combo": "请同时按下组合键",
                    "continuous": f"连续录入中 · {len(self.macro.steps)} 张卡片",
                }[self.record.mode]
            )
            self.heading.setStyleSheet(f"color:{c.accent}")
            self.error.setText(
                {
                    "replace": "按下新按键或组合键 · Esc 取消",
                    "key": "请按一个键 · Esc 取消",
                    "combo": "按住第一个键，再按其他键，松开完成 · Esc 取消",
                    "continuous": "正在录入 · 支持组合键 · Esc 结束",
                }[self.record.mode]
            )
            self.error.setStyleSheet(f"color:{c.accent}")
            return
        m = self.macro
        for i, s in enumerate(m.steps):
            if isinstance(s, InvalidStep):
                self.warn(f"第 {i + 1} 步需换键或删除：{s.problem}"[:110])
                return
        if not m.steps:
            self.error.setText("请添加按键或鼠标动作")
            return
        try:
            self.item = {
                **self.original,
                "trigger_key": "+".join(keys),
                "sequence": [encode_action(s) for s in m.steps],
                "repeat_count": m.rounds,
                "repeat_interval_ms": m.gap,
                "jitter_mode": m.mode,
                "jitter_percent": asdict(m.amounts),
            }
            for field, value in (("key_interval_ms", m.interval), ("key_hold_ms", m.hold)):
                if value is None:
                    self.item.pop(field, None)
                else:
                    self.item[field] = value
            compile_macro(self.item)
        except ValueError as exc:
            self.warn(str(exc)[:110])
            return
        self.save.setEnabled(bool(keys))
        effective = m.timing(self.default)
        text = "拖动卡片排序 · 双击换键 · 模拟播放不会发送按键"
        if effective.jitter:
            samples = []
            for title, ms, pct in (
                ("次间隔", self.current.gap if self.current.count > 1 else None, effective.amounts.gap),
                ("轮间隔", m.gap if m.rounds > 1 else None, effective.amounts.rounds),
            ):
                if ms is not None:
                    samples.append(
                        f"{title} {max(int(ms > 0), round(ms * (1 - pct / 100)))}–{round(ms * (1 + pct / 100))} ms"
                    )
            text = " · ".join(samples) or "已开启随机浮动，预览显示基准时间"
        self.error.setText(text)

    def accept(self):
        self.validate()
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
        for title, control, value in [
            ("按下间隔", self.interval, t.interval),
            ("默认按住", self.hold, t.hold),
        ]:
            control.setButtonSymbols(QSpinBox.NoButtons)
            control.setRange(0, 60000)
            control.setValue(value)
            control.setSuffix(" ms")
            times.addWidget(caption(title))
            times.addWidget(control, 1)
        layout.addLayout(times)
        layout.addWidget(caption("按下间隔包含按住时间。指定长按时，松开即进入下一步。", "muted"))
        self.jitter = QCheckBox("启用随机时间浮动")
        self.jitter.setChecked(values["jitter"])
        layout.addWidget(self.jitter)
        self.rates = Percentages()
        self.rates.load(t.amounts)
        self.rates.setVisible(t.jitter)
        self.jitter.toggled.connect(self.rates.setVisible)
        layout.addWidget(self.rates)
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
                    "jitter_percent": asdict(self.rates.value()),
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
