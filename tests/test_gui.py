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
from quickskill.sequence import Step, parse
from quickskill.storage import Store, compile_macro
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
        e.record.click()
        QTest.keyClick(e.record, Qt.Key_Up)
        QTest.keyClick(e.record, Qt.Key_C, Qt.ControlModifier)
        QTest.keyClick(e.record, Qt.Key_V, Qt.ControlModifier | Qt.ShiftModifier)
        QTest.keyClick(e.record, Qt.Key_Escape)
        self.assertFalse(e.record.recording)
        self.assertEqual(e.macro.steps, parse("上 Ctrl+C Ctrl+Shift+V"))
        e.select(0)
        e.ms.setValue(200)
        self.assertEqual(e.current, Step(("up",), 200))
        e.edit(1, 0, Step(("x2",)))
        self.assertTrue(e.save.isEnabled())
        self.assertEqual(len(e.preview.strip.slots), 4)
        e.hotkey.setText("q+alt")
        self.assertFalse(e.save.isEnabled())
        e.hotkey.setText("alt+r")
        e.accept()
        self.assertEqual(compile_macro(e.item), e.macro)
        bad = Editor(
            self.w, [{"trigger_key": "alt+r", "sequence": ["a", "上下z"]}], self.store.settings, 0
        )
        self.assertIn("第 2 步", bad.error.text())
        self.assertFalse(bad.save.isEnabled())
        bad.swap_keys(("z",))
        self.assertTrue(bad.save.isEnabled())
        bad.reject()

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

    def test_global_and_macro_jitter(self):
        settings = Settings(self.w, self.store.settings, self.w.updates.check)
        self.assertFalse(settings.jitter.isChecked())
        settings.jitter.click()
        settings.rates.inputs["wait"].setValue(34)
        settings.accept()
        saved = Store(self.store.folder).settings
        self.assertTrue(saved["jitter"])
        e = Editor(self.w, [], saved)
        e.example()
        self.assertEqual(e.preview.plan.timing.amounts.wait, 34)
        e.mode.setCurrentIndex(1)
        self.assertFalse(e.preview.plan.timing.jitter)
        e.mode.setCurrentIndex(2)
        e.rates.inputs["wait"].setValue(0)
        self.assertTrue(e.preview.plan.timing.jitter)
        self.assertEqual(e.preview.plan.timing.amounts.wait, 0)
        self.assertEqual(saved["jitter_percent"]["wait"], 34)
        e.close()

    def test_direct_key_and_playback_progress(self):
        e = Editor(self.w, [], self.store.settings)
        e.show()
        app.processEvents()

        e.add_button.click()
        app.processEvents()
        e.activateWindow()
        app.processEvents()
        self.assertTrue(e.record.hasFocus())
        QTest.keyClick(e.record, Qt.Key_A)
        self.assertFalse(e.record.recording)
        self.assertEqual(e.current, Step(("a",)))
        e.count.setValue(3)
        e.rounds.setValue(2)
        e.preview.play.click()
        with patch.object(e.preview, "elapsed") as elapsed:
            for now, card, n in ((120, 0, 2), (220, 0, 3), (500, -1, 0), (1230, 0, 1)):
                elapsed.elapsed.return_value = now
                e.preview.tick()
                self.assertEqual((e.cards.playing, e.cards.iteration), (card, n))
            self.assertIn("2/2", e.preview.summary.text())
            elapsed.elapsed.return_value = 2000
            e.preview.tick()
        self.assertFalse(e.preview.timer.isActive())
        self.assertFalse(self.device.events)
        e.close()

    def test_direct_combo_and_trigger_errors(self):
        self.load()
        e = Editor(self.w, self.w.items, self.store.settings)
        e.show()
        app.processEvents()
        self.assertIn("请填写触发键", e.trigger_error.text())
        self.assertNotIn("触发键", e.error.text())
        e.hotkey.setText("Alt+Q")
        self.assertIn("已使用", e.trigger_error.text())
        e.hotkey.setText("F8")
        self.assertFalse(e.trigger_error.text())
        e.combo_button.click()
        QTest.keyClick(e.record, Qt.Key_W)
        self.assertFalse(e.macro.steps)
        QTest.keyPress(e.record, Qt.Key_Q)
        QTest.keyPress(e.record, Qt.Key_W)
        self.assertIn("Q+W", e.heading.text())
        QTest.keyRelease(e.record, Qt.Key_Q)
        QTest.keyRelease(e.record, Qt.Key_W)
        self.assertFalse(e.record.recording)
        e.combo_button.click()
        QTest.keyClick(e.record, Qt.Key_V, Qt.ControlModifier | Qt.ShiftModifier)
        e.wait_button.click()
        self.assertEqual(e.macro.steps, parse("Q+W Ctrl+Shift+V 等待200ms"))
        e.combo_button.click()
        QTest.keyPress(e.record, Qt.Key_Q)
        QTest.keyClick(e.record, Qt.Key_Escape)
        QTest.keyRelease(e.record, Qt.Key_Q)
        self.assertEqual(len(e.macro.steps), 3)
        self.assertTrue(e.save.isEnabled())
        e.close()

    def test_timing_choices_popup_and_keyboard(self):
        e = Editor(self.w, [], self.store.settings)
        e.example()
        e.show()
        app.processEvents()
        for combo in (e.time_mode, e.mode):
            combo.showPopup()
            app.processEvents()
            view = combo.view()
            self.assertTrue(view.isVisible())
            self.assertEqual(view.verticalScrollBar().maximum(), 0)
            last = combo.model().index(combo.count() - 1, 0)
            rect = view.visualRect(last)
            self.assertGreaterEqual(rect.height(), 34)
            self.assertTrue(view.viewport().rect().contains(rect))
            QTest.keyClick(view, Qt.Key_Down)
            QTest.keyClick(view, Qt.Key_Escape)
            self.assertEqual(combo.currentIndex(), 0)
            combo.showPopup()
            app.processEvents()
            QTest.mouseClick(view.viewport(), Qt.LeftButton, pos=rect.center())
            self.assertEqual(combo.currentIndex(), combo.count() - 1)
        self.assertTrue(e.time_fields.isVisible())
        self.assertTrue(e.rates.isVisible())
        e.close()

    def test_macro_and_action_timing(self):
        e = Editor(self.w, [], self.store.settings)
        e.example()
        e.select(0)
        self.assertEqual(e.time_mode.currentIndex(), 0)
        self.assertTrue(e.time_fields.isHidden())
        self.assertNotIn("key_interval_ms", e.item)
        self.assertNotIn("key_hold_ms", e.item)
        e.time_mode.setCurrentIndex(1)
        self.assertFalse(e.time_fields.isHidden())
        self.assertEqual((e.interval.value(), e.hold.value()), (80, 10))
        e.interval.setValue(120)
        self.assertEqual(e.macro.hold, 10)
        self.assertEqual(e.preview.plan.total, 330)
        e.hold.setValue(35)
        self.assertEqual(e.ms.value(), 35)
        self.assertEqual(e.cards.hold, 35)
        self.assertEqual(e.preview.plan.total, 355)
        e.ms.setValue(25)
        self.assertEqual(e.preview.plan.total, 260)
        self.assertEqual(e.macro.steps[0].ms, 25)
        e.reset_hold.click()
        self.assertIsNone(e.macro.steps[0].ms)
        self.assertEqual(e.preview.plan.total, 355)
        self.assertEqual(compile_macro(e.item), e.macro)
        saved = e.item.copy()
        other = Editor(self.w, [saved], self.store.settings, 0)
        self.assertEqual(other.preview.plan.total, 355)
        self.assertEqual(other.time_mode.currentIndex(), 1)
        self.assertFalse(other.time_fields.isHidden())
        other.time_mode.setCurrentIndex(0)
        self.assertTrue(other.time_fields.isHidden())
        self.assertEqual(other.preview.plan.total, 290)
        self.assertNotIn("key_interval_ms", other.item)
        self.assertNotIn("key_hold_ms", other.item)
        other.undo.click()
        self.assertFalse(other.time_fields.isHidden())
        self.assertEqual(other.preview.plan.total, 355)
        other.close()
        e.close()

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
        e.edit(0, 0, *parse("A Ctrl + C 等待200ms X2"))
        e.preview.expand.click()
        app.processEvents()
        e.preview.strip.clicked.emit(1)
        self.assertEqual(e.current.keys, ("ctrl", "c"))
        e.ms.setValue(200)
        e.count.setValue(3)
        e.gap.setValue(25)
        self.assertEqual(e.macro.steps[1], Step(("ctrl", "c"), 200, 3, 25))
        e.preview.strip.clicked.emit(4)
        self.assertEqual(e.current, Step((), 200))
        e.ms.setValue(50)
        self.assertEqual(e.preview.strip.slots[4].step.ms, 50)
        e.close()

    def test_editor_repeat_undo_reorder_and_copy(self):
        e = Editor(self.w, [], self.store.settings)
        e.example()
        e.show()
        app.processEvents()
        e.select(0)
        e.count.setValue(4)
        e.gap.setValue(5)
        e.rounds.setValue(2)
        e.round_gap.setValue(500)
        e.mode.setCurrentIndex(2)
        e.rates.inputs["gap"].setValue(20)
        before = e.macro
        self.assertEqual(before.amounts.gap, 20)
        self.assertEqual(e.preview.plan.actions, 10)
        timeline = [(s.start, s.end) for s in e.preview.strip.slots]
        e.split_button.click()
        self.assertEqual(len(e.macro.steps), 6)
        self.assertEqual(timeline, [(s.start, s.end) for s in e.preview.strip.slots])
        QTest.keyClick(e.cards, Qt.Key_Z, Qt.ControlModifier)
        self.assertEqual(e.macro, before)
        QTest.keyClick(e.cards, Qt.Key_Y, Qt.ControlModifier)
        self.assertEqual(len(e.macro.steps), 6)
        e.undo.click()
        QTest.keyClick(e.cards, Qt.Key_C, Qt.ControlModifier)
        QTest.keyClick(e.cards, Qt.Key_V, Qt.ControlModifier)
        self.assertEqual(e.macro.steps[:2], (before.steps[0],) * 2)
        QTest.keyClick(e.cards, Qt.Key_Delete)
        self.assertEqual(e.macro, before)
        p1 = e.cards.rects[0].center()
        p2 = e.cards.rects[2].center()
        QTest.mousePress(e.cards, Qt.LeftButton, pos=p1)
        QTest.mouseMove(e.cards, p2)
        QTest.mouseRelease(e.cards, Qt.LeftButton, pos=p2)
        self.assertEqual(e.macro.steps[-1], before.steps[0])
        e.accept()
        self.store.save({"a": [e.item]})
        saved = Store(self.store.folder).profiles["a"]
        self.assertEqual(compile_macro(saved[0]), e.macro)
        copy = Editor(self.w, saved, self.store.settings, 0, True)
        self.assertEqual(copy.macro, e.macro)
        self.assertFalse(copy.hotkey.text())
        copy.close()

    def test_record_insert_replace_and_cancel(self):
        e = Editor(self.w, [], self.store.settings)
        e.example()
        e.show()
        app.processEvents()
        e.begin_insert(1)
        QTest.keyClick(e.record, Qt.Key_Shift)
        QTest.keyClick(e.record, Qt.Key_W)
        QTest.keyClick(e.record, Qt.Key_W)
        QTest.keyClick(e.record, Qt.Key_Tab)
        e.name.setFocus()
        app.processEvents()
        self.assertFalse(e.record.recording)
        self.assertEqual(e.macro.steps, parse("W Shift W W Tab 等待200ms E"))
        e.replace_key()
        QTest.keyClick(e.record, Qt.Key_Z, Qt.ControlModifier)
        self.assertFalse(e.record.recording)
        self.assertEqual(e.current.keys, ("ctrl", "z"))
        e.replace_key()
        QTest.keyClick(e.record, Qt.Key_Escape)
        self.assertEqual(e.current.keys, ("ctrl", "z"))
        self.assertFalse(self.device.events)
        e.reject()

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
        e.edit(0, 0, *parse("上 下 左 右 " * 125))
        e.preview.expand.click()
        app.processEvents()
        self.assertEqual(len(e.preview.plan.cards), 500)
        self.assertGreater(e.scroll.verticalScrollBar().maximum(), 0)
        self.assertEqual(len(e.preview.strip.slots), 64)
        e.preview.next.click()
        self.assertEqual(e.preview.strip.slots[0].index, 64)
        e.edit(0, 500, *parse("上 下"))
        app.processEvents()
        self.assertEqual(e.preview.scroll.horizontalScrollBar().maximum(), 0)
        self.assertEqual(e.scroll.verticalScrollBar().maximum(), 0)
        e.close()

    @patch("quickskill.updates.__version__", "2.0.0")
    def test_update_fallback_does_not_follow_unknown_links(self):
        from unittest.mock import Mock

        from PySide6.QtCore import QUrl

        from quickskill.updates import LATEST

        updates = self.w.updates
        updates.network = Mock()
        api = updates.network.get.return_value
        api.attribute.return_value = 403
        page = updates.network.head.return_value
        with (
            patch.object(QMessageBox, "question", return_value=QMessageBox.No) as prompt,
            patch.object(QMessageBox, "information") as info,
        ):
            updates.check(False)
            updates.check(True)
            updates.done()
            self.assertEqual(updates.network.head.call_args.args[0].url().toString(), LATEST)
            page.attribute.return_value = QUrl("/intmian/quick_skill/releases/tag/v2.1.0")
            updates.done()
            info.assert_not_called()
            self.assertEqual(prompt.call_args.args[1], "发现新版本")
            prompt.reset_mock()
            updates.check(False)
            updates.done()
            page.attribute.return_value = QUrl("https://example.org/releases/tag/v3.0")
            updates.done()
            prompt.assert_not_called()
            self.assertIsNone(updates.reply)
