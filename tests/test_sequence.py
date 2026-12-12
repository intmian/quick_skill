import unittest
from unittest.mock import patch

from quickskill.sequence import MOUSE, VK, Step, Timing, label, parse, timeline, trigger
from quickskill.storage import compile_item, compile_profile


class SequenceTests(unittest.TestCase):
    def test_issue_examples(self):
        seq = parse("上 下 z '700 上 右 Z 空700ms 按住左键(52ms) rp20 x150 x2")
        self.assertEqual(seq[0], Step(("up",)))
        self.assertEqual(seq[3], Step((), 700))
        self.assertEqual(seq[7], seq[3])
        self.assertEqual(
            seq[8:], (Step(("MLeft",), 52), Step(("MRight",), 20), Step(("x1",), 50), Step(("x2",)))
        )
        self.assertEqual(parse("A A+W W W+D U@200ms")[-1], Step(("u",), 200))
        self.assertEqual(parse("Ctrl + 鼠标右键"), (Step(("ctrl", "MRight")),))
        self.assertEqual(trigger(" x1 + ALT "), ("alt", "x1"))

    def test_all_display_text_round_trips(self):
        for key in (*VK, *MOUSE):
            with self.subTest(key=key):
                if key != "f12":
                    self.assertEqual(trigger(label([key])), (key,))
                for keys in ((key,), ("ctrl", key) if key != "ctrl" else (key,)):
                    for ms in (None, 180):
                        step = Step(keys, ms)
                        self.assertEqual(parse(step.label), (step,))
        self.assertEqual(parse("鼠标左键@0ms"), parse("lp0"))

    def test_errors_point_to_step(self):
        for bad in (
            "上下z",
            "等待-1",
            "等待1.5ms",
            "lp100000",
            "x1@-1",
            "rp|",
            "a@0",
            "alt+",
            "u@12.5",
            "u+u",
            "???",
            "等待猫",
            "空1h",
            "w@60001",
            " ",
            "等待200ms",
        ):
            with self.subTest(bad=bad), self.assertRaises(ValueError):
                parse(bad)
        with self.assertRaisesRegex(ValueError, "第 3 步"):
            parse("x y bad")
        with self.assertRaises(ValueError):
            parse("x " * 501)
        with self.assertRaises(ValueError):
            trigger("ctrl+f12")

    def test_timeline_includes_all_delays(self):
        slots = timeline(parse("等待100ms W 等待200ms E U@250 x150 x1 等待50ms"), Timing())
        self.assertEqual(
            [(s.start, s.end) for s in slots],
            [
                (0, 100),
                (100, 110),
                (180, 380),
                (380, 390),
                (460, 710),
                (710, 760),
                (760, 770),
                (840, 890),
            ],
        )
        self.assertEqual(timeline(parse("a a"), Timing(10, 100))[-1].end, 200)
        with patch("quickskill.sequence.random.uniform", return_value=1.1):
            steps = parse("w 等待200ms e")
            self.assertEqual(timeline(steps, Timing(jitter=True))[-1].end, 290)
            self.assertEqual(timeline(steps, Timing(jitter=True), live=True)[-1].end, 319)

    def test_conflicts_and_invalid_item(self):
        a = {"trigger_key": "Ctrl+X1", "sequence": ["w"]}
        b = {"trigger_key": "侧后键+control", "sequence": ["e"]}
        with self.assertRaisesRegex(ValueError, "重复"):
            compile_profile([a, b])
        with self.assertRaisesRegex(ValueError, "监听开关"):
            compile_profile([a], "x1+ctrl")
        with self.assertRaisesRegex(ValueError, "已使用"):
            compile_item(b, [a])
        with self.assertRaisesRegex(ValueError, "第 2 条宏"):
            compile_profile([a, {"trigger_key": "y", "sequence": ["invalid"]}])
        self.assertEqual(a["sequence"], ["w"])
