import os
import tempfile
import unittest
from unittest.mock import patch

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from PySide6.QtCore import Qt, QTimer
from PySide6.QtTest import QTest
from PySide6.QtWidgets import QApplication, QMessageBox, QSystemTrayIcon

from gui import Window, application
from quickskill.dialogs import Editor, Settings
from quickskill.storage import Store
from quickskill.updates import version
from tests.test_runtime import FakeDevice


def setUpModule():
    global app
    app = QApplication.instance() or application()
    app.setQuitOnLastWindowClosed(False)


class DesktopTests(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.store = Store(temp.name)
        self.device = FakeDevice()
        with patch.object(QSystemTrayIcon, "isSystemTrayAvailable", return_value=False):
            self.w = Window(self.store, self.device)
        self.w.show()
        app.processEvents()

    def tearDown(self):
        self.w.close()
        self.w.deleteLater()
        app.processEvents()

    def load(self):
        items = [
            {"trigger_key": "alt+q", "sequence": ["上", "下", "z"], "name": "方向组合"},
            {"trigger_key": "x2", "sequence": ["rp80"], "name": "长按"},
        ]
        self.w.save({"Test": items, "Empty": []}, "Test")
        app.processEvents()

    def test_first_run_and_example(self):
        self.assertFalse(self.w.switch.isEnabled())
        self.assertTrue(self.w.empty.isVisible())

        def accept():
            dialog = QApplication.activeModalWidget()
            dialog.save.click()

        QTimer.singleShot(0, accept)
        self.w.example.click()
        self.assertTrue(self.w.switch.isEnabled())
        self.assertEqual(self.w.items[0]["trigger_key"], "alt+q")
        self.assertEqual(self.w.preview.strip.slots[-1].end, 290)
        self.w.preview.play.click()
        self.assertTrue(self.w.preview.timer.isActive())
        self.assertFalse(self.device.events)
        self.assertEqual(self.device.listen_count, 0)
        self.w.preview.play.click()
        self.assertFalse(self.w.preview.timer.isActive())

    def test_filter_and_edit(self):
        self.load()
        self.w.search.setText("长按")
        self.assertEqual(self.w.index(), 1)

        def change():
            dialog = QApplication.activeModalWidget()
            dialog.name.setText("改名")
            dialog.accept()

        QTimer.singleShot(0, change)
        self.w.edit()
        self.assertEqual(self.w.items[1]["name"], "改名")
        self.assertEqual(self.w.items[0]["name"], "方向组合")
        self.w.search.setText("没有")
        self.assertIsNone(self.w.index())
        self.assertTrue(self.w.empty.isVisible())
        self.w.search.clear()
        self.assertEqual(self.w.index(), 0)
        self.w.profile_menu.actions()[1].trigger()
        self.assertEqual(self.w.current, "Empty")
        self.assertFalse(self.w.switch.isEnabled())

    def test_delete_never_restarts(self):
        self.load()
        self.w.search.setText("x2")
        with patch.object(QMessageBox, "question", return_value=QMessageBox.Yes):
            self.w.remove()
        self.assertEqual(len(self.w.items), 1)
        self.assertEqual(self.w.items[0]["trigger_key"], "alt+q")
        self.assertEqual(self.device.listen_count, 0)
        self.assertFalse(self.w.running)

    def test_editor_round_trip_and_record(self):
        self.load()
        e = Editor(self.w, self.w.items, self.store.settings)
        e.show()
        app.processEvents()
        e.hotkey.record()
        QTest.keyClick(e.hotkey, Qt.Key_F5, Qt.ControlModifier)
        self.assertEqual(e.hotkey.text(), "Ctrl+F5")
        e.insert("上")
        e.hold()
        self.assertEqual(e.sequence.toPlainText().strip(), "上@200ms")
        e.insert("x2")
        self.assertTrue(e.save.isEnabled())
        self.assertEqual(len(e.preview.strip.slots), 2)
        e.hotkey.setText("q+alt")
        self.assertFalse(e.save.isEnabled())
        e.hotkey.setText("alt+r")
        e.sequence.setPlainText("a 上下z")
        self.assertIn("第 2 步", e.error.text())
        self.assertFalse(e.save.isEnabled())
        e.reject()

    def test_theme_persistence_and_resize(self):
        self.load()
        self.assertFalse(self.store.settings["dark"])
        self.w.theme_button.click()
        self.assertTrue(Store(self.store.folder).settings["dark"])
        self.w.theme_button.click()
        self.assertFalse(Store(self.store.folder).settings["dark"])
        for width, height in [(550, 360), (710, 464), (1140, 800)]:
            self.w.resize(width, height)
            app.processEvents()
            self.assertEqual(self.w.width(), width)
            self.assertEqual(self.w.preview.scroll.horizontalScrollBar().maximum(), 0)
            self.assertGreater(self.w.table.viewport().height(), 65)

    def test_settings_toggle_emergency_stop(self):
        self.load()
        s = Settings(self.w, self.store.settings, self.w.updates.check)
        s.toggle.setText("F8")
        s.interval.setValue(145)
        s.accept()
        self.assertEqual(self.store.settings["key_interval"], 0.145)
        self.device.input("f8", True)
        app.processEvents()
        self.assertTrue(self.w.running)
        self.device.input("f8", True)
        app.processEvents()
        self.assertTrue(self.w.running)
        self.device.input("f8", False)
        self.assertFalse(self.w.add_button.isEnabled())
        self.device.input("f12", True)
        app.processEvents()
        self.assertFalse(self.w.running)
        self.assertTrue(self.w.add_button.isEnabled())
        self.assertTrue(self.device.listen_count)

    def test_invalid_old_item_can_be_repaired(self):
        self.w.save({"a": [{"trigger_key": "not-a-key", "sequence": ["y"]}]}, "a")
        with patch.object(QMessageBox, "warning") as warning:
            self.w.start()
            warning.assert_called_once()
        self.assertFalse(self.w.running)
        self.assertEqual(self.device.listen_count, 0)
        self.assertIn("不认识", self.w.feedback.text())

    def test_version_check(self):
        self.assertGreater(version("v2.10"), version("2.2.1"))
        self.assertEqual(version("v1.3"), (1, 3, 0))
        for invalid in ("1", "v1.2beta", "latest", 1):
            with self.assertRaises(ValueError):
                version(invalid)

    def test_preview_selects_combination_and_wait(self):
        e = Editor(self.w, [], self.store.settings)
        e.show()
        e.hotkey.setText("F6")
        e.sequence.setPlainText("A  Ctrl + C 等待200ms X2")
        app.processEvents()
        e.preview.strip.clicked.emit(1)
        self.assertEqual(e.sequence.textCursor().selectedText(), "Ctrl + C")
        e.hold()
        self.assertEqual(e.sequence.toPlainText(), "A  Ctrl+C@200ms 等待200ms X2")
        e.preview.strip.clicked.emit(2)
        self.assertEqual(e.sequence.textCursor().selectedText(), "等待200ms")
        e.insert("等待50ms")
        self.assertEqual(e.preview.strip.slots[2].step.ms, 50)
        e.close()

    def test_apply_settings_rollback(self):
        self.load()
        with self.assertRaises(ValueError):
            self.w.apply_settings({**self.store.settings, "toggle": "alt+q"})
        self.assertFalse(self.device.listen_count)
        with (
            patch.object(self.store, "configure", side_effect=PermissionError),
            self.assertRaises(PermissionError),
        ):
            self.w.apply_settings({**self.store.settings, "toggle": "f8"})
        self.assertFalse(self.device.listen_count)
        self.assertEqual(self.store.settings["toggle"], "")

    def test_last_running_profile_and_shutdown(self):
        self.load()
        self.w.start()
        self.assertEqual(Store(self.store.folder).settings["last_profile"], "Test")
        self.assertTrue(self.w.running)
        worker = self.w.manager.worker
        self.w.shutdown()
        self.assertFalse(worker.is_alive())
        self.assertEqual(self.device.listen_count, 0)

    def test_long_sequence_scroll_and_invalid_legacy(self):
        e = Editor(self.w, [], self.store.settings)
        e.show()
        e.sequence.setPlainText("上 下 左 右 " * 125)
        app.processEvents()
        self.assertEqual(len(e.preview.strip.slots), 500)
        self.assertGreater(e.preview.scroll.horizontalScrollBar().maximum(), 0)
        e.sequence.setPlainText("上 下")
        app.processEvents()
        self.assertEqual(e.preview.scroll.horizontalScrollBar().maximum(), 0)
        e.close()

    def test_update_fallback_does_not_follow_unknown_links(self):
        from unittest.mock import Mock

        from PySide6.QtCore import QUrl

        from quickskill.updates import LATEST

        updates = self.w.updates
        updates.network = Mock()
        api = updates.network.get.return_value
        api.attribute.return_value = 403
        page = updates.network.head.return_value
        with patch.object(QMessageBox, "question", return_value=QMessageBox.No) as prompt:
            updates.check(False)
            updates.check(True)
            updates.done()
            self.assertEqual(updates.network.head.call_args.args[0].url().toString(), LATEST)
            page.attribute.return_value = QUrl("/intmian/quick_skill/releases/tag/v2.1.0")
            updates.done()
            self.assertEqual(prompt.call_args.args[1], "发现新版本")
            prompt.reset_mock()
            updates.check(False)
            updates.done()
            page.attribute.return_value = QUrl("https://example.org/releases/tag/v3.0")
            updates.done()
            prompt.assert_not_called()
            self.assertIsNone(updates.reply)
