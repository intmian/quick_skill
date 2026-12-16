"""Quick Skill desktop entry point."""

import sys
from pathlib import Path

from PySide6.QtCore import QLibraryInfo, QLockFile, Qt, QTimer, QTranslator, Signal
from PySide6.QtGui import QFont, QKeySequence, QShortcut
from PySide6.QtWidgets import (
    QAbstractItemView,
    QApplication,
    QFileDialog,
    QHeaderView,
    QInputDialog,
    QLineEdit,
    QMainWindow,
    QMenu,
    QMessageBox,
    QPushButton,
    QSizePolicy,
    QSystemTrayIcon,
    QTableView,
    QWidget,
)

from quick_mgr import QuickCastManager
from quickskill.dialogs import Editor, Settings, help_dialog
from quickskill.sequence import trigger
from quickskill.storage import Store, compile_profile, merge, read, timing, write
from quickskill.table import Cells, Macros
from quickskill.theme import apply_theme
from quickskill.theme import colors as c
from quickskill.updates import Updates
from quickskill.widgets import KeyArt, Preview, box, button, caption, icon, rule, update_icon


class Window(QMainWindow):
    event_received = Signal(str, str)

    def __init__(self, store, device=None):
        super().__init__()
        self.store = store
        apply_theme(store.settings["dark"])
        self.device = device
        last = store.settings["last_profile"]
        self.current = last if last in store.profiles else next(iter(store.profiles))
        self.running = False
        self.exiting = False
        self.tray = None
        self.updates = Updates(self)
        self.manager = QuickCastManager(device, self.event_received.emit) if device else None
        self.event_received.connect(self.receive, Qt.QueuedConnection)
        self.setWindowTitle("Quick Skill · 快速施法")
        self.setWindowIcon(icon("logo", "#122D29"))
        self.resize(710, 464)
        self.setMinimumSize(550, 360)
        body = QWidget()
        body.setObjectName("body")
        self.setCentralWidget(body)
        content = box(body, True, 6)
        content.setContentsMargins(16, 14, 16, 10)
        content.addLayout(self.header())
        content.addWidget(rule())
        content.addLayout(self.toolbar())
        self.table = self.make_table()
        content.addWidget(self.table, 1)
        self.empty = self.empty_state()
        content.addWidget(self.empty, 1)
        self.preview = Preview()
        self.preview.strip.setToolTip("上方为开始时刻，下方为持续时间。色块宽度仅作示意。")
        content.addWidget(self.preview)
        status = box()
        status.addWidget(self.badge)
        self.feedback = caption("", "small")
        self.feedback.setSizePolicy(QSizePolicy.Ignored, QSizePolicy.Preferred)
        status.addWidget(self.feedback, 1)
        self.info = caption("", "small")
        status.addWidget(self.info)
        content.addLayout(status)
        self.setup_tray()
        self.reload(self.current)
        self.state()
        for key, fn in (
            ("Ctrl+N", self.add),
            ("Ctrl+F", self.search.setFocus),
            ("F1", self.help),
            ("F12", self.stop),
            ("Ctrl+Q", self.quit),
        ):
            QShortcut(QKeySequence(key), self, activated=fn)
        if device and store.settings["toggle"]:
            try:
                self.listen(store.settings["toggle"])
            except OSError as exc:
                self.feedback.setText(str(exc))
        if store.settings["updates"]:
            QTimer.singleShot(500, lambda: self.updates.check(False))

    @property
    def items(self):
        return self.store.profiles[self.current]

    def header(self):
        row = box(gap=7)
        logo = caption("")
        logo.setPixmap(icon("logo", "#122D29").pixmap(27, 27))
        row.addWidget(logo)
        row.addWidget(caption("Quick Skill", "brand"))
        row.addSpacing(6)
        row.addWidget(caption(" / ", "muted"))
        self.profiles = button("", None, "profile", "layers", "切换或管理方案")
        self.profile_menu = QMenu(self.profiles)
        self.profiles.setMenu(self.profile_menu)
        row.addWidget(self.profiles)
        row.addStretch()
        self.theme_button = button(
            "",
            self.toggle_theme,
            "flat",
            "sun" if self.store.settings["dark"] else "moon",
            "切换浅色 / 深色",
        )
        row.addWidget(self.theme_button)
        self.options = button("", self.settings, "flat", "gear", "设置")
        row.addWidget(self.options)
        more = button("", None, "flat", "more", "帮助与退出")
        menu = QMenu(more)
        menu.addAction("使用指南    F1", self.help)
        menu.addAction("检查更新", lambda: self.updates.check(True))
        menu.addSeparator()
        menu.addAction("退出程序    Ctrl+Q", self.quit)
        more.setMenu(menu)
        row.addWidget(more)
        self.badge = caption("", "badge")
        self.switch = button("开始监听", self.toggle, "primary", "play")
        row.addWidget(self.switch)
        row.setContentsMargins(1, 0, 0, 6)
        return row

    def toolbar(self):
        row = box(gap=6)
        self.count = caption("", "heading")
        row.addWidget(self.count)
        row.addStretch()
        self.search = QLineEdit()
        self.search.setPlaceholderText("搜索按键或名称")
        self.search.setClearButtonEnabled(True)
        self.search.setMaximumWidth(165)
        self.search_icon = self.search.addAction(icon("search"), QLineEdit.LeadingPosition)
        self.search.textChanged.connect(self.filter)
        row.addWidget(self.search)
        self.add_button = button(" 添加宏", self.add, "", "plus", "添加宏 · Ctrl+N")
        row.addWidget(self.add_button)
        return row

    def row_menu(self, point):
        index = self.table.indexAt(point)
        if not index.isValid() or self.running:
            return
        self.table.selectRow(index.row())
        menu = QMenu(self.table)
        menu.addAction(icon("edit"), "编辑宏", self.edit)
        menu.addAction(icon("copy"), "复制宏", lambda: self.edit(copy=True))
        menu.addSeparator()
        menu.addAction(icon("trash"), "删除宏", self.remove)
        menu.exec(self.table.viewport().mapToGlobal(point))
        menu.deleteLater()

    def make_table(self):
        table = QTableView()
        self.model = Macros(self)
        table.setModel(self.model)
        table.setItemDelegate(Cells(table))
        table.setSelectionBehavior(QAbstractItemView.SelectRows)
        table.setSelectionMode(QAbstractItemView.SingleSelection)
        table.setEditTriggers(QAbstractItemView.NoEditTriggers)
        table.setShowGrid(False)
        table.setVerticalScrollMode(QAbstractItemView.ScrollPerPixel)
        table.setMouseTracking(True)
        table.verticalHeader().hide()
        table.verticalHeader().setDefaultSectionSize(39)
        header = table.horizontalHeader()
        header.hide()
        header.setSectionResizeMode(2, QHeaderView.Stretch)
        header.setMinimumSectionSize(28)
        table.setColumnWidth(0, 115)
        table.setColumnWidth(1, 112)
        table.setColumnWidth(3, 89)
        table.setColumnWidth(4, 32)
        table.setContextMenuPolicy(Qt.CustomContextMenu)
        table.customContextMenuRequested.connect(self.row_menu)
        table.clicked.connect(
            lambda idx: self.row_menu(table.visualRect(idx).center()) if idx.column() == 4 else None
        )
        table.doubleClicked.connect(self.edit)
        table.selectionModel().currentRowChanged.connect(self.selection)
        for key, fn in (
            ("Delete", self.remove),
            ("Return", self.edit),
            ("Ctrl+D", lambda: self.edit(copy=True)),
        ):
            shortcut = QShortcut(QKeySequence(key), table, activated=fn)
            shortcut.setContext(Qt.WidgetShortcut)
        return table

    def empty_state(self):
        panel = QWidget()
        layout = box(panel, True, 8)
        layout.addStretch()
        self.art = KeyArt()
        layout.addWidget(self.art, 0, Qt.AlignCenter)
        self.empty_title = caption("", "title")
        layout.addWidget(self.empty_title, 0, Qt.AlignCenter)
        self.empty_hint = caption("", "muted")
        layout.addWidget(self.empty_hint, 0, Qt.AlignCenter)
        layout.addSpacing(5)
        self.example = button(" 试用示例", lambda: self.editor(example=True), "primary", "play")
        layout.addWidget(self.example, 0, Qt.AlignCenter)
        layout.addStretch()
        return panel

    def reload(self, name, index=0):
        menu = self.profile_menu
        menu.clear()
        for profile in self.store.profiles:
            action = menu.addAction(
                profile.replace("&", "&&"), lambda checked=False, n=profile: self.select(n)
            )
            action.setCheckable(True)
            action.setChecked(profile == name)
        menu.addSeparator()
        for op in ("新建", "重命名", "复制"):
            menu.addAction(op + "方案", lambda checked=False, v=op: self.profile(v))
        menu.addAction("导入方案", self.import_file)
        menu.addAction("导出当前方案", self.export_file)
        menu.addSeparator()
        menu.addAction("删除当前方案", self.delete_profile)
        self.select(name, index)

    def select(self, name, index=0):
        self.current = name
        for action in self.profile_menu.actions():
            if action.isCheckable():
                action.setChecked(action.text() == name.replace("&", "&&"))
        self.profiles.setText(
            " "
            + self.profiles.fontMetrics().elidedText(name, Qt.ElideRight, 102).replace("&", "&&")
            + "  ▾"
        )
        self.profiles.setToolTip(name + " · 切换或管理方案")
        self.count.setText(f"宏列表   /   {len(self.items):02d}" if self.items else "宏列表")
        self.search.setVisible(bool(self.items))
        self.search.blockSignals(True)
        self.search.clear()
        self.search.blockSignals(False)
        settings = self.store.settings
        self.model.load(self.items, timing(settings), settings["toggle"], "")
        self.show_rows(index)
        self.state()

    def filter(self, query):
        self.model.filter(query)
        self.show_rows(0)

    def show_rows(self, index):
        found = bool(self.model.visible)
        self.table.setVisible(found)
        self.empty.setVisible(not found)
        self.empty_title.setText("没有匹配的宏" if self.items else "添加第一条宏")
        self.empty_hint.setText(
            "换个关键词试试" if self.items else "用 Alt+Q 依次按下 W 和 E，先模拟播放看看效果。"
        )
        self.example.setVisible(not self.items)
        self.art.setVisible(not self.items)
        if found:
            self.table.selectRow(min(index, len(self.model.visible) - 1))
        self.selection()

    def index(self):
        row = self.table.currentIndex().row()
        if 0 <= row < len(self.model.visible):
            return self.model.visible[row]
        return None

    def selection(self):
        index = self.index()
        self.preview.setVisible(index is not None)
        self.preview.load(self.model.rows[index].plan if index is not None else None)
        if not self.running:
            error = self.model.rows[index].error if index is not None else ""
            self.feedback.setText(
                error
                or (
                    ("双击编辑  ·  F12 停止监听" if self.items else "F1 使用指南")
                    if self.device
                    else "仅编辑与预览 · 全局监听需要 Windows"
                )
            )
            self.feedback.setToolTip(self.feedback.text())

    def save(self, new, name, index=0):
        try:
            self.store.save(new)
        except (OSError, ValueError) as exc:
            QMessageBox.warning(self, "保存失败", str(exc))
            return False
        self.reload(name, index)
        return True

    def profile(self, op):
        if self.running:
            return
        initial = {"新建": "", "复制": self.current + " 副本", "重命名": self.current}[op]
        name, ok = QInputDialog.getText(self, op + "方案", "方案名称", text=initial)
        if not ok:
            return
        name = name.strip()
        if not name or name in self.store.profiles:
            QMessageBox.warning(self, op + "方案", "请输入未使用的方案名称")
            return
        if op == "重命名":
            new = {name if k == self.current else k: v for k, v in self.store.profiles.items()}
        else:
            new = {**self.store.profiles, name: self.items.copy() if op == "复制" else []}
        self.save(new, name)

    def delete_profile(self):
        if (
            QMessageBox.question(
                self,
                "删除方案",
                f"删除「{self.current}」和其中的 {len(self.items)} 条宏？",
                QMessageBox.Yes | QMessageBox.No,
                QMessageBox.No,
            )
            != QMessageBox.Yes
        ):
            return
        new = self.store.profiles.copy()
        del new[self.current]
        self.save(new or {"默认方案": []}, next(iter(new), "默认方案"))

    def add(self):
        self.editor()

    def edit(self, *args, copy=False):
        if self.index() is not None:
            self.editor(self.index(), copy)

    def editor(self, index=None, copy=False, example=False):
        if self.running:
            return
        dialog = Editor(self, self.items, self.store.settings, index, copy)
        if example:
            dialog.example()
        while dialog.exec():
            items = self.items.copy()
            if index is None or copy:
                items.append(dialog.item)
                selected = len(items) - 1
            else:
                items[index] = dialog.item
                selected = index
            if self.save({**self.store.profiles, self.current: items}, self.current, selected):
                break
        dialog.deleteLater()

    def remove(self):
        index = self.index()
        if self.running or index is None:
            return
        if (
            QMessageBox.question(
                self,
                "删除宏",
                f"删除触发键为「{self.items[index]['trigger_key']}」的宏？",
                QMessageBox.Yes | QMessageBox.No,
                QMessageBox.No,
            )
            == QMessageBox.Yes
        ):
            items = self.items.copy()
            del items[index]
            self.save({**self.store.profiles, self.current: items}, self.current, index)

    def import_file(self):
        filename, _ = QFileDialog.getOpenFileName(self, "导入方案", "", "JSON (*.json)")
        if filename:
            try:
                new = merge(self.store.profiles, read(Path(filename)), self.store.settings["toggle"])
                self.save(new, next(k for k in new if k not in self.store.profiles))
            except (ValueError, OSError) as exc:
                QMessageBox.warning(self, "无法导入", str(exc))

    def export_file(self):
        filename, _ = QFileDialog.getSaveFileName(
            self, "导出当前方案", "QuickSkill-profile.json", "JSON (*.json)"
        )
        if filename:
            try:
                path = Path(filename).resolve()
                if path in (self.store.macros.resolve(), self.store.config.resolve()):
                    raise ValueError("请导出到其他文件，避免覆盖正在使用的配置")
                write(path, {self.current: self.items})
            except (ValueError, OSError) as exc:
                QMessageBox.warning(self, "无法导出", str(exc))

    def toggle_theme(self):
        dark = not self.store.settings["dark"]
        try:
            self.store.configure({"dark": dark})
        except (ValueError, OSError) as exc:
            QMessageBox.warning(self, "无法保存外观", str(exc))
            return
        apply_theme(dark)
        self.theme_button.setProperty("symbol", "sun" if dark else "moon")
        for b in self.findChildren(QPushButton):
            update_icon(b)
        self.preview.graphic.setPixmap(icon("wave", c.accent).pixmap(16, 16))
        self.search_icon.setIcon(icon("search"))
        self.state()

    def settings(self):
        dialog = Settings(self, self.store.settings, self.updates.check)
        dialog.exec()
        dialog.deleteLater()

    def help(self):
        help_dialog(self)

    def apply_settings(self, values):
        toggle = values["toggle"]
        if toggle:
            for name, items in self.store.profiles.items():
                for item in items:
                    try:
                        keys = trigger(item["trigger_key"])
                    except ValueError:
                        continue
                    if set(keys) == set(trigger(toggle)):
                        raise ValueError(f"开关键与「{name}」中的触发键冲突")
        old = self.store.settings["toggle"]
        if self.device and toggle != old:
            self.listen(toggle)
        try:
            self.store.configure(values)
        except (ValueError, OSError):
            if self.device and toggle != old:
                self.listen(old)
            raise
        self.select(self.current, self.index() or 0)

    def listen(self, toggle):
        if not self.running or not toggle:
            self.manager.configure(trigger(toggle) if toggle else ())
        if toggle or self.running:
            self.device.listen(
                self.manager.input, lambda message: self.event_received.emit("error", message)
            )
        else:
            self.device.unlisten()

    def toggle(self):
        if self.running:
            self.stop()
        else:
            self.start()

    def start(self):
        if (
            self.running
            or self.exiting
            or not self.device
            or QApplication.activeModalWidget()
            or QApplication.activePopupWidget()
        ):
            return
        settings = self.store.settings
        try:
            bindings = compile_profile(self.items, settings["toggle"])
            if settings["last_profile"] != self.current:
                self.store.configure({"last_profile": self.current})
            self.running = True
            self.listen(settings["toggle"])
            self.manager.start(bindings, timing(settings), settings["target"])
        except (ValueError, OSError) as exc:
            self.running = False
            self.restore()
            QMessageBox.warning(self, "无法开始监听", str(exc))
        self.state()

    def stop(self):
        if not self.running:
            return
        self.running = False
        self.manager.stop()
        self.state()
        if not self.store.settings["toggle"]:
            try:
                self.listen("")
            except OSError as exc:
                self.feedback.setText(str(exc))

    def receive(self, action, message):
        if self.exiting:
            return
        if action == "start":
            self.start()
        elif action == "stop":
            self.stop()
        elif action == "error":
            self.stop()
            self.restore()
            QMessageBox.warning(self, "监听已停止", message)
        elif self.running:
            self.feedback.setText(message + "  ·  F12 停止监听")

    def state(self):
        settings = self.store.settings
        t = timing(settings)
        active = self.running
        for w in (self.profiles, self.add_button, self.options):
            w.setEnabled(not active)
        self.selection()
        if active:
            self.feedback.setText("等待触发  ·  F12 停止监听")
        target = settings["target"] or "所有窗口"
        self.info.setText(
            f"{target[:25]}   ·   间隔 {t.interval} ms   ·   按住 {t.hold} ms"
            + ("   ·   随机" if t.jitter else "")
        )
        self.info.setToolTip(target)
        self.badge.setText("●  监听中" if active else "●  未监听")
        self.badge.setObjectName("live" if active else "badge")
        self.switch.setText(" 停止监听" if active else " 开始监听")
        self.switch.setObjectName("danger" if active else "primary")
        self.switch.setEnabled(bool(self.device and self.items))
        self.switch.setIcon(
            icon("stop" if active else "play", c.on_accent if self.switch.isEnabled() else c.faint)
        )
        self.switch.setToolTip(
            settings["toggle"] or ("F12 停止监听" if self.device else "全局监听仅支持 Windows")
        )
        for w in (self.switch, self.badge):
            w.style().unpolish(w)
            w.style().polish(w)
        if self.tray:
            self.tray.setIcon(icon("logo", "#079774" if active else "#122D29"))
            self.tray.setToolTip(f"Quick Skill · {self.current} · {self.badge.text()}")
            self.tray_toggle.setText(self.switch.text())
            self.tray_toggle.setEnabled(self.switch.isEnabled())

    def setup_tray(self):
        if not self.device or not QSystemTrayIcon.isSystemTrayAvailable():
            return
        self.tray = QSystemTrayIcon(self)
        menu = QMenu(self)
        menu.addAction("显示主窗口", self.restore)
        self.tray_toggle = menu.addAction("开始监听", lambda: QTimer.singleShot(0, self.toggle))
        menu.addSeparator()
        menu.addAction("退出程序", self.quit)
        self.tray.setContextMenu(menu)
        self.tray.activated.connect(self.tray_click)
        self.tray.setIcon(self.windowIcon())
        self.tray.show()

    def tray_click(self, reason):
        if reason == QSystemTrayIcon.DoubleClick:
            self.restore()

    def restore(self):
        self.showNormal()
        self.raise_()
        self.activateWindow()

    def quit(self):
        self.exiting = True
        self.close()
        QApplication.quit()

    def closeEvent(self, event):
        if (
            not self.exiting
            and self.tray
            and self.tray.isSystemTrayAvailable()
            and self.store.settings["tray"]
        ):
            event.ignore()
            self.hide()
            self.tray.showMessage("Quick Skill", self.badge.text() + " · 双击图标恢复，右键退出")
            return
        self.shutdown()
        event.accept()

    def shutdown(self):
        if self.tray:
            self.tray.hide()
        if self.manager:
            self.manager.close()
            self.manager = None
            self.device.unlisten()


def application():
    app = QApplication(sys.argv)
    app.setApplicationName("Quick Skill")
    app.setStyle("Fusion")
    translation = QTranslator(app)
    if translation.load("qtbase_zh_CN", QLibraryInfo.path(QLibraryInfo.TranslationsPath)):
        app.installTranslator(translation)
    app.setFont(QFont("Microsoft YaHei UI" if sys.platform == "win32" else "PingFang SC", 10))
    apply_theme(False)
    return app


def main():
    app = application()
    if "--smoke-test" in sys.argv:
        # Stylesheet icons require Qt's SVG image plugin, even when QSvgRenderer works.
        from PySide6.QtGui import QPixmap

        assets = Path(__file__).resolve().parent / "quickskill"
        for filename in ("chevron-up.svg", "chevron-down.svg", "check.svg", "check-dark.svg"):
            if QPixmap(str(assets / filename)).isNull():
                return 2
    folder = Path(sys.executable if getattr(sys, "frozen", False) else __file__).resolve().parent
    if (folder / "python313._pth").exists():
        folder = folder.parent
    lock = QLockFile(str(folder / "quick-skill.lock"))
    if not lock.tryLock(0):
        QMessageBox.warning(
            None, "无法启动", "请检查托盘中是否已运行 Quick Skill，并确保程序文件夹可写。"
        )
        return 0
    try:
        store = Store(folder)
    except (OSError, ValueError) as exc:
        QMessageBox.critical(
            None,
            "配置读取失败",
            f"{exc}\n\n原文件未修改。请检查 {folder} 下的 JSON 文件，或从 .bak 恢复后重试。",
        )
        return 1
    device = None
    if sys.platform == "win32":
        from quickskill.windows import Windows

        device = Windows()
    window = Window(store, device)
    app.aboutToQuit.connect(window.shutdown)
    window.show()
    if "--smoke-test" in sys.argv:
        QTimer.singleShot(300, window.quit)
    return app.exec()


if __name__ == "__main__":
    sys.exit(main())
