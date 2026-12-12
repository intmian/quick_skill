"""Input routing and cancellable playback. No OS or device access on import."""

import threading
from contextlib import nullcontext
from time import monotonic

from quickskill.sequence import MODIFIERS, timeline


def play(slots, send, cancelled, valid, clock=monotonic):
    """Wait against the original deadline, including leading and trailing waits."""
    start = clock()
    held = []

    def wait(ms):
        while not cancelled.is_set():
            remaining = start + ms / 1000 - clock()
            if remaining <= 0:
                return valid()
            if cancelled.wait(min(remaining, 0.025)) or not valid():
                return False
        return False

    def release():
        error = None
        while held:
            key = held.pop()
            try:
                send(key, False)
            except Exception as exc:
                error = exc
        if error:
            raise error

    try:
        for slot in slots:
            if not wait(slot.start):
                return False
            for key in slot.step.keys:
                if cancelled.is_set():
                    return False
                send(key, True)
                held.append(key)
            if not wait(slot.end):
                return False
            release()
        return True
    finally:
        release()


class QuickCastManager:
    """Single-flight playback. Hook callbacks never wait for a macro to finish."""

    def __init__(self, device, notify):
        self.device = device
        self.notify = notify
        self.guard = threading.Lock()
        self.down = set()
        self.toggle = frozenset()
        self.bindings = {}
        self.job = None
        self.cancel = threading.Event()
        self.closing = False
        self.ready = threading.Event()
        self.worker = threading.Thread(target=self._work, daemon=True)
        self.worker.start()

    def configure(self, toggle=()):
        with self.guard:
            self.toggle = frozenset(toggle)
            self.down.clear()

    def start(self, bindings, timing, target=""):
        with self.guard:
            self.bindings = bindings
            self.timing = timing
            self.target = target

    def stop(self):
        with self.guard:
            self._stop()

    def _stop(self):
        self.bindings = {}
        self.cancel.set()

    def close(self):
        with self.guard:
            self._stop()
            self.closing = True
            self.ready.set()
        self.worker.join(timeout=2)

    def input(self, key, pressed):
        event = None
        with self.guard:
            if not pressed:
                self.down.discard(key)
                return
            if key in self.down or self.closing:
                return
            self.down.add(key)
            if key == "f12" and self.bindings:
                self._stop()
                event = "stop"
            elif self.toggle and self.toggle == self.down:
                if self.bindings:
                    self._stop()
                    event = "stop"
                else:
                    event = "start"
            elif self.bindings and self.job is None:
                steps = self.bindings.get(frozenset(self.down))
                if steps:
                    foreground = self.device.foreground()
                    if not foreground:
                        return
                    self.cancel = threading.Event()
                    self.job = (steps, self.timing, self.target, foreground, self.cancel)
                    self.ready.set()
        if event:
            self.notify(event, "")

    def _work(self):
        while True:
            self.ready.wait()
            with self.guard:
                self.ready.clear()
                if self.closing:
                    return
                job = self.job
            try:
                self._run(*job)
            except Exception as exc:
                self.stop()
                self.notify("error", str(exc))
            finally:
                with self.guard:
                    self.job = None

    def _run(self, steps, timing, target, window, cancel):
        def valid():
            return self.device.foreground() == window

        if cancel.is_set() or not valid():
            return
        if not self.device.allowed(window, target):
            self.notify("status", "前台窗口不匹配，已跳过")
            return
        # Do not send Ctrl/Alt etc. into the target, or release a held trigger.
        blocked = set(MODIFIERS).union(*(s.keys for s in steps))
        deadline = monotonic() + 3
        while True:
            with self.guard:
                if not self.down.intersection(blocked):
                    break
            if cancel.wait(0.005) or not valid():
                return
            if monotonic() >= deadline:
                self.notify("status", "请松开触发键后重试")
                return
        slots = timeline(steps, timing, live=True)
        with getattr(self.device, "precision_timer", nullcontext)():
            completed = play(slots, self.device.send, cancel, valid)
        if completed:
            self.notify("status", f"已执行 · {len(steps)} 步")
        elif not cancel.is_set():
            self.notify("status", "前台窗口已切换，已中止")
