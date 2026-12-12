import ctypes
import sys
import threading
import time
import unittest

from quick_mgr import QuickCastManager, play
from quickskill.sequence import Timing, parse, timeline
from quickskill.windows import Input, KeyHook, Mouse, Windows, decode, packet


class SimulatedClock:
    def __init__(self):
        self.now = 0

    def wait(self, seconds):
        self.now += seconds

    def is_set(self):
        return False


class PlayerTests(unittest.TestCase):
    def test_deadlines_and_release_order(self):
        timer = SimulatedClock()
        log = []

        def send(key, pressed):
            log.append((key, pressed, round(timer.now * 1000)))
            timer.now += 0.002

        slots = timeline(parse("等待70ms ctrl+c F2@100ms 等待50ms"), Timing())
        self.assertTrue(play(slots, send, timer, lambda: True, lambda: timer.now))
        self.assertEqual(
            log,
            [
                ("ctrl", True, 70),
                ("c", True, 72),
                ("c", False, 80),
                ("ctrl", False, 82),
                ("f2", True, 150),
                ("f2", False, 250),
            ],
        )
        self.assertAlmostEqual(timer.now, 0.3)

    def test_error_during_chord(self):
        log = []

        def send(key, pressed):
            if key == "x1":
                raise OSError
            log.append((key, pressed))

        with self.assertRaises(OSError):
            play(timeline(parse("ctrl+shift+x1"), Timing()), send, threading.Event(), lambda: True)
        self.assertEqual(log, [("ctrl", True), ("shift", True), ("shift", False), ("ctrl", False)])

    def test_release_failure_still_releases_others(self):
        log = []

        def send(key, pressed):
            log.append((key, pressed))
            if not pressed and key == "x1":
                raise OSError

        with self.assertRaises(OSError):
            play(timeline(parse("ctrl+x1"), Timing()), send, threading.Event(), lambda: True)
        self.assertEqual(log[-1], ("ctrl", False))


class FakeDevice:
    def __init__(self):
        self.window = 1
        self.events = []
        self.callbacks = []
        self.signal = threading.Event()
        self.listen_count = 0

    def foreground(self):
        return self.window

    def allowed(self, window, target):
        return not target or target == "notepad.exe"

    def send(self, key, pressed):
        self.events.append((key, pressed))
        self.signal.set()

    def notify(self, action, message):
        self.callbacks.append(action)

    def listen(self, on_input, on_error):
        self.input = on_input
        self.listen_count += 1

    def unlisten(self):
        self.listen_count = 0


class ManagerTests(unittest.TestCase):
    def setUp(self):
        self.device = FakeDevice()
        self.manager = QuickCastManager(self.device, self.device.notify)
        self.addCleanup(self.manager.close)
        self.input = self.manager.input

    def start(self, seq, target="", keys=("q",)):
        self.manager.start({frozenset(keys): parse(seq)}, Timing(), target)
        for key in keys:
            self.input(key, True)

    def idle(self):
        deadline = time.monotonic() + 1
        while self.manager.job and time.monotonic() < deadline:
            time.sleep(0.001)
        self.assertIsNone(self.manager.job)

    def test_cancel_no_backlog_or_repeat(self):
        self.start("MLeft@60000 a")
        self.assertTrue(self.device.signal.wait(1))
        self.input("q", False)
        self.input("q", True)
        self.input("f12", True)
        self.idle()
        self.assertEqual(self.device.events, [("MLeft", True), ("MLeft", False)])
        self.assertFalse(self.manager.bindings)
        self.assertIn("stop", self.device.callbacks)

    def test_wait_for_modifiers(self):
        self.start("w", keys=("alt", "x1"))
        self.assertFalse(self.device.signal.wait(0.025))
        self.input("alt", False)
        self.idle()
        self.assertEqual(self.device.events, [("w", True), ("w", False)])

    def test_auto_repeat_only_fires_once(self):
        self.start("x1")
        self.idle()
        for _ in range(8):
            self.input("q", True)
        self.idle()
        self.assertEqual(len(self.device.events), 2)
        self.input("q", False)
        self.input("q", True)
        self.idle()
        self.assertEqual(len(self.device.events), 4)

    def test_toggle_and_stop_when_disabled(self):
        self.manager.configure(("f8",))
        self.input("f8", True)
        self.input("f8", True)
        self.input("f8", False)
        self.start("等待2000ms e")
        self.input("q", False)
        self.input("f8", True)
        self.idle()
        self.assertEqual(self.device.callbacks, ["start", "stop"])
        self.assertFalse(self.device.events)

    def test_target_and_window_change(self):
        self.start("w", "other.exe")
        self.idle()
        self.assertFalse(self.device.events)
        self.input("q", False)
        self.start("x2@5000 w", "notepad.exe")
        self.assertTrue(self.device.signal.wait(1))
        self.device.window = 2
        self.idle()
        self.assertEqual(self.device.events, [("x2", True), ("x2", False)])

    def test_runtime_error_can_restart(self):
        send = self.device.send

        def fail(*args):
            raise OSError("failed")

        self.device.send = fail
        self.start("w")
        self.idle()
        self.assertIn("error", self.device.callbacks)
        self.assertFalse(self.manager.bindings)
        self.device.send = send
        self.input("q", False)
        self.start("w")
        self.idle()
        self.assertEqual(len(self.device.events), 2)


class WindowsTests(unittest.TestCase):
    def test_struct_layout(self):
        self.assertEqual(ctypes.sizeof(Input), 40 if ctypes.sizeof(ctypes.c_void_p) == 8 else 28)
        self.assertEqual(Mouse.flags.offset, 12)
        self.assertEqual(Input.data.offset, ctypes.sizeof(ctypes.c_void_p))

    def test_keyboard_packets(self):
        self.assertEqual(packet("up", True, 72).data.key.flags, 9)
        self.assertEqual(packet("up", False, 72).data.key.flags, 11)
        self.assertEqual(packet("a", False, 30).data.key.flags, 10)
        self.assertEqual(decode(0x104, KeyHook(vk=0xA4)), ("alt", True))
        self.assertEqual(decode(0x101, KeyHook(vk=65)), ("a", False))
        self.assertIsNone(decode(0x104, KeyHook(vk=65, flags=16)))

    def test_mouse_packets(self):
        self.assertEqual(packet("x2", True).data.mouse.data, 2)
        self.assertEqual(packet("x1", False).data.mouse.flags, 256)
        self.assertEqual(decode(0x20B, Mouse(data=1 << 16)), ("x1", True))
        self.assertEqual(decode(0x20C, Mouse(data=2 << 16)), ("x2", False))
        self.assertIsNone(decode(0x201, Mouse(flags=1)))
        self.assertIsNone(decode(0x200, Mouse()))

    @unittest.skipUnless(sys.platform == "win32", "requires Win32")
    def test_hook_lifecycle(self):
        windows = Windows()
        errors = []
        for _ in range(2):
            windows.listen(lambda *_: None, errors.append)
            self.assertTrue(windows.thread.is_alive())
            windows.unlisten()
            self.assertFalse(windows.thread.is_alive())
        self.assertFalse(errors)

    def test_timer_precision_is_paired_even_on_error(self):
        from unittest.mock import Mock

        device = Windows.__new__(Windows)
        device.timer = Mock()
        device.timer.timeBeginPeriod.return_value = 0
        with self.assertRaises(OSError), device.precision_timer():
            raise OSError("failed")
        device.timer.timeEndPeriod.assert_called_once_with(1)
        device.timer.timeBeginPeriod.return_value = 1
        with device.precision_timer():
            pass
        device.timer.timeEndPeriod.assert_called_once_with(1)
