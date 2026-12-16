import unittest
from dataclasses import replace
from unittest.mock import patch

from quick_mgr import QuickCastManager, play
from quickskill.sequence import Jitter, Macro, Plan, Step, Timing, parse, schedule
from quickskill.storage import compile_macro, merge, options, timing
from tests.test_runtime import FakeDevice, SimulatedClock


class RepeatTests(unittest.TestCase):
    def test_preview_matches_playback_and_split(self):
        chord = Step(("ctrl", "c"), 20, 3, 15)
        macro = Macro((*parse("等待3ms Q"), chord, *parse("E 等待40ms")), 2, 300)
        default = Timing()
        plan = Plan(macro, default)
        slots = list(schedule(macro, default, live=True))
        self.assertEqual(
            [(s.start, s.end) for s in slots[:7]],
            [(0, 3), (3, 13), (83, 103), (118, 138), (153, 173), (173, 183), (253, 293)],
        )
        self.assertEqual(slots[7].start, 593)
        self.assertEqual(plan.total, 886)
        self.assertEqual(plan.actions, 10)
        self.assertEqual(list(plan.page(0, 64)), slots)
        self.assertEqual(list(plan.page(5, 4)), slots[5:9])
        for n, slot in enumerate(slots):
            self.assertEqual(plan.locate(slot.start), (n, slot.index, slot.iteration, slot.cycle))
        split = replace(macro, steps=macro.steps[:2] + chord.split() + macro.steps[3:])

        def simulate(m):
            clock = SimulatedClock()
            events = []

            def send(k, on):
                events.append((round(clock.now * 1000), k, on))

            self.assertTrue(play(schedule(m, default), send, clock, lambda: True, lambda: clock.now))
            self.assertEqual(round(clock.now * 1000), plan.total)
            return events

        self.assertEqual(simulate(split), simulate(macro))
        self.assertEqual(
            simulate(macro)[2:6],
            [(83, "ctrl", True), (83, "c", True), (103, "c", False), (103, "ctrl", False)],
        )

    def test_random_per_action_per_round_and_overrides(self):
        config = options(
            {
                "jitter": True,
                "jitter_percent": {"interval": 10, "hold": 20, "wait": 30, "gap": 40, "rounds": 50},
            }
        )
        m = Macro((Step(("x1",), None, 2, 100), Step((), 100)), 2, 100)
        t = timing(config)
        with patch("quickskill.sequence.random.uniform", side_effect=lambda a, b: b) as sample:
            slots = list(schedule(m, t, live=True))
            self.assertEqual([(s.start, s.end) for s in slots[:3]], [(0, 12), (152, 164), (240, 370)])
            self.assertEqual(slots[3].start, 520)
            self.assertEqual(sample.call_count, 11)
            sample.reset_mock()
            self.assertEqual(list(schedule(replace(m, mode="off"), t, live=True)), list(schedule(m, t)))
            sample.assert_not_called()
            local = replace(m, mode="custom", amounts=Jitter(0, 0, 0, 10, 0))
            self.assertEqual(list(schedule(local, Timing(), live=True))[1].start, 120)
            self.assertEqual(sample.call_count, 2)
            self.assertEqual(Plan(local, Timing()).total, Plan(m, t).total)
            self.assertEqual(sample.call_count, 2)

    def test_large_page_and_zero_intervals(self):
        m = Macro((Step(("x1",), 0, 999, 0),), 999, 0)
        p = Plan(m, Timing())
        self.assertEqual(p.total, 0)
        self.assertEqual(p.actions, 998001)
        self.assertEqual(len(p.cards), 1)
        self.assertEqual([(s.cycle, s.iteration) for s in p.page(997999, 64)], [(999, 998), (999, 999)])

    def test_live_macro_overrides_preserve_defaults_and_zero(self):
        t = Timing(60, 20)
        for config, starts, holds in [
            ({"key_interval_ms": 150}, [0, 150], [20, 20]),
            ({"key_hold_ms": 0}, [0, 60], [0, 0]),
            ({"key_hold_ms": 30, "key_interval_ms": 0}, [0, 30], [30, 30]),
            ({}, [0, 60], [20, 20]),
        ]:
            macro = compile_macro(dict(config, sequence=["W", "Q+E"]))
            slots = list(schedule(macro, t, live=True))
            self.assertEqual(slots, list(Plan(macro, t).page(0, 64)))
            self.assertEqual([s.start for s in slots], starts)
            self.assertEqual([s.end - s.start for s in slots], holds)

    def test_validation(self):
        base = {"trigger_key": "q", "sequence": ["Ctrl", "+", "C"]}
        self.assertEqual(compile_macro(base).steps, parse("Ctrl+C"))
        for changes in [
            {"repeat_count": True},
            {"key_interval_ms": True},
            {"key_hold_ms": 60001},
            {"repeat_count": 1000},
            {"repeat_interval_ms": -1},
            {"sequence": ["Ctrl+"]},
            {"jitter_mode": "preset"},
            {"jitter_percent": {"hold": 101}},
            {"sequence": [{"action": "等待100ms", "count": 2}]},
            {"sequence": [{"action": "W", "count": 0}]},
            {"sequence": [{"action": "W", "after_ms": 60001}]},
            {"sequence": [{"action": "A", "gap_ms": False}]},
            {"sequence": [{"action": "A", "count": 999}] * 2, "repeat_count": 999},
        ]:
            with self.subTest(changes=changes), self.assertRaises(ValueError):
                merge({}, {"new": [{**base, **changes}]})
        with self.assertRaises(ValueError):
            options({"jitter_percent": {"gap": -1}})

    def test_cancel_during_each_gap(self):
        for action in (True, False):
            with self.subTest(action=action):
                dev = FakeDevice()
                manager = QuickCastManager(dev, dev.notify)
                try:
                    m = Macro((Step(("a",), 1, 2 if action else 1, 5000),), 2, 5000)
                    manager.start({frozenset(("q",)): m}, Timing())
                    released = dev.signal

                    def send(k, on):
                        dev.events.append((k, on))
                        if not on:
                            released.set()

                    dev.send = send
                    manager.input("q", True)
                    self.assertTrue(released.wait(1))
                    manager.input("f12", True)
                    self.assertFalse(manager.bindings)
                finally:
                    manager.close()
                self.assertFalse(manager.worker.is_alive())
                self.assertEqual(dev.events, [("a", True), ("a", False)])
