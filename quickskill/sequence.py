"""One grammar and one clock for the editor, the preview and the player."""

import random
import re
from dataclasses import dataclass, replace
from functools import lru_cache
from typing import Optional, Tuple

MOUSE = {"MLeft": "鼠标左键", "MRight": "鼠标右键", "x1": "侧后键", "x2": "侧前键", "middle": "鼠标中键"}
DIRECTIONS = {"up": "上", "down": "下", "left": "左", "right": "右"}
MODIFIERS = ("ctrl", "alt", "shift", "win")
VK = {
    **{chr(i).lower(): i for i in (*range(48, 58), *range(65, 91))},
    **{f"f{i}": 111 + i for i in range(1, 25)},
    **{f"num{i}": 96 + i for i in range(10)},
    "backspace": 8,
    "tab": 9,
    "enter": 13,
    "shift": 16,
    "ctrl": 17,
    "alt": 18,
    "pause": 19,
    "capslock": 20,
    "esc": 27,
    "space": 32,
    "pageup": 33,
    "pagedown": 34,
    "end": 35,
    "home": 36,
    "left": 37,
    "up": 38,
    "right": 39,
    "down": 40,
    "printscreen": 44,
    "insert": 45,
    "delete": 46,
    "win": 91,
    "multiply": 106,
    "add": 107,
    "subtract": 109,
    "decimal": 110,
    "divide": 111,
    "numlock": 144,
    "scrolllock": 145,
    ";": 186,
    "=": 187,
    ",": 188,
    "-": 189,
    ".": 190,
    "/": 191,
    "grave": 192,
    "[": 219,
    "\\": 220,
    "]": 221,
    "'": 222,
}
DISPLAY = {**MOUSE, **DIRECTIONS, **{k: k.title() for k in MODIFIERS}, "space": "空格", "enter": "回车"}
ALIASES = {
    **{k.lower(): k for k in MOUSE},
    **{v: k for k, v in DISPLAY.items()},
    "lp": "MLeft",
    "rp": "MRight",
    "左键": "MLeft",
    "右键": "MRight",
    "中键": "middle",
    "鼠标侧后键": "x1",
    "鼠标侧前键": "x2",
    "control": "ctrl",
    "windows": "win",
    "escape": "esc",
    "return": "enter",
    "del": "delete",
    "ins": "insert",
    "pgup": "pageup",
    "pgdn": "pagedown",
    "↑": "up",
    "↓": "down",
    "←": "left",
    "→": "right",
    "退格": "backspace",
    "删除": "delete",
}
MAX_MS = 60000
MAX_STEPS = 500
MAX_REPEAT = 999


@dataclass(frozen=True)
class Step:
    keys: Tuple[str, ...]
    ms: Optional[int] = None
    count: int = 1
    gap: int = 100
    # Splitting a repeated card retains the exact release-to-press gap.
    after: Optional[int] = None

    def split(self):
        single = replace(self, count=1)
        return (replace(single, after=self.gap),) * (self.count - 1) + (single,)

    @property
    def label(self):
        if not self.keys:
            return f"等待{self.ms}ms"
        return label(self.keys) + (f"@{self.ms}ms" if self.ms is not None else "")


@dataclass(frozen=True)
class Jitter:
    interval: int = 15
    hold: int = 5
    wait: int = 5
    gap: int = 5
    rounds: int = 5


@dataclass(frozen=True)
class Timing:
    interval: int = 80
    hold: int = 10
    jitter: bool = False
    amounts: Jitter = Jitter()


@dataclass(frozen=True)
class Macro:
    steps: Tuple[Step, ...]
    rounds: int = 1
    gap: int = 1000
    mode: str = "inherit"
    amounts: Jitter = Jitter()
    interval: Optional[int] = None
    hold: Optional[int] = None

    def timing(self, default):
        return Timing(
            default.interval if self.interval is None else self.interval,
            default.hold if self.hold is None else self.hold,
            default.jitter if self.mode == "inherit" else self.mode == "custom",
            default.amounts if self.mode == "inherit" else self.amounts,
        )


@dataclass(frozen=True)
class Slot:
    step: Step
    start: int
    end: int
    index: int = 0
    iteration: int = 1
    cycle: int = 1


def label(keys):
    return "+".join(DISPLAY.get(k, k.upper()) for k in keys)


@lru_cache(maxsize=1024)
def chord(raw):
    keys = []
    for part in raw.split("+"):
        name = part.strip().lower()
        if not name:
            raise ValueError("请在 + 两边填写键名，例如 Ctrl+C")
        key = ALIASES.get(name, name)
        if key not in VK and key not in MOUSE:
            if any(ch in name for ch in "上下左右") and len(name) > 1:
                raise ValueError("每个动作之间加空格，例如 上 下 Z")
            raise ValueError(f"不认识「{part}」，请检查键名或用空格隔开动作")
        if key in keys:
            raise ValueError(f"同一组合中重复了 {part}")
        keys.append(key)
    if len(keys) > 6:
        raise ValueError("一个组合最多 6 个键")
    return tuple(sorted(keys, key=lambda k: MODIFIERS.index(k) if k in MODIFIERS else len(MODIFIERS)))


def trigger(raw):
    keys = chord(raw)
    if "f12" in keys:
        raise ValueError("F12 保留用于紧急停止")
    return keys


def duration(raw, minimum=0):
    if not re.fullmatch(r"[0-9]{1,6}", raw) or not minimum <= int(raw) <= MAX_MS:
        raise ValueError(f"时长应为 {minimum}–{MAX_MS} 的整数，单位为毫秒")
    return int(raw)


@lru_cache(maxsize=512)
def parse_step(token):
    token = token.lower()
    wait = re.fullmatch(r"(?:等待|空|wait|\x60|['’](?=\d))(.+?)(?:ms|毫秒)?", token)
    if wait and not token.startswith("空格"):
        return Step((), duration(wait[1]))
    if token == chr(96):
        raise ValueError("等待缺少时长，例如 等待200ms")
    legacy = re.fullmatch(r"(lp|rp|x1|x2)(\d+)(?:ms)?|按住(左键|右键|侧后键|侧前键)\((\d+)ms\)", token)
    if legacy:
        return Step(chord(legacy[1] or legacy[3]), duration(legacy[2] or legacy[4]))
    if "@" in token:
        name, ms = token.split("@", 1)
        keys = chord(name)
        minimum = 0 if len(keys) == 1 and keys[0] in MOUSE else 1
        return Step(keys, duration(ms.removesuffix("ms"), minimum))
    return Step(chord(token))


def tokens_of(text):
    """Keep malformed chords intact so validation never drops invalid keys."""
    compact = " ".join(text.split())
    return compact.replace(" +", "+").replace("+ ", "+").split()


def parse(text):
    if len(text) > 65536:
        raise ValueError("按键序列过长")
    tokens = tokens_of(text)
    if len(tokens) > MAX_STEPS:
        raise ValueError(f"最多支持 {MAX_STEPS} 个动作")
    steps = []
    for i, token in enumerate(tokens, 1):
        try:
            steps.append(parse_step(token))
        except ValueError as exc:
            raise ValueError(f"第 {i} 步「{token}」：{exc}") from exc
    if not any(s.keys for s in steps):
        raise ValueError("请至少添加一个按键或鼠标动作")
    return tuple(steps)


def schedule(macro, default, *, live=False, compact=False):
    """Stream real events, or calculate one nominal span per card in one round."""
    timing = macro.timing(default)
    pct = timing.amounts

    def vary(ms, percent):
        if live and timing.jitter and ms and percent:
            return max(1, round(ms * random.uniform(1 - percent / 100, 1 + percent / 100)))
        return ms

    now = 0
    for cycle in range(1, (1 if compact else macro.rounds) + 1):
        if cycle > 1:
            now += vary(macro.gap, pct.rounds)
        for index, step in enumerate(macro.steps):
            for n in range(1, (1 if compact else step.count) + 1):
                hold = step.ms if step.ms is not None else timing.hold
                length = vary(hold, pct.hold if step.keys else pct.wait)
                end = now + length
                if compact:
                    end += (step.count - 1) * (length + step.gap)
                yield Slot(step, now, end, index, n, cycle)
                now = end
                if not compact and n < step.count:
                    now += vary(step.gap, pct.gap)
                elif index + 1 < len(macro.steps):
                    if step.after is not None:
                        now += vary(step.after, pct.gap)
                    elif step.ms is None:
                        now += max(0, vary(timing.interval, pct.interval) - length)


def timeline(steps, timing, *, live=False):
    return tuple(schedule(Macro(steps), timing, live=live))


class Plan:
    """Constant space per card, even for large round counts."""

    def __init__(self, macro, default):
        self.macro = macro
        self.timing = macro.timing(default)
        self.cards = tuple(schedule(macro, default, compact=True))
        self.duration = self.cards[-1].end
        self.period = self.duration + macro.gap
        self.total = self.period * macro.rounds - macro.gap
        self.size = sum(s.count for s in macro.steps)
        self.actions = sum(s.count for s in macro.steps if s.keys) * macro.rounds

    def stride(self, step):
        return (self.timing.hold if step.ms is None else step.ms) + step.gap

    def page(self, offset, limit):
        """Jump directly to the requested events, including across round boundaries."""
        cycle, skip = divmod(offset, self.size)
        while cycle < self.macro.rounds:
            for card in self.cards:
                step = card.step
                if skip >= step.count:
                    skip -= step.count
                    continue
                stride = self.stride(step)
                for i in range(skip, step.count):
                    start = cycle * self.period + card.start + i * stride
                    yield Slot(step, start, start + stride - step.gap, card.index, i + 1, cycle + 1)
                    limit -= 1
                    if not limit:
                        return
                skip = 0
            cycle += 1

    def locate(self, elapsed):
        if elapsed >= self.total:
            return (
                self.size * self.macro.rounds - 1,
                len(self.cards) - 1,
                self.cards[-1].step.count,
                self.macro.rounds,
            )
        cycle, local = divmod(elapsed, max(1, self.period))
        cycle = min(cycle, self.macro.rounds - 1)
        offset = cycle * self.size
        for card in self.cards:
            if card.index + 1 == len(self.cards) or self.cards[card.index + 1].start > local:
                step = card.step
                n = min(step.count - 1, (local - card.start) // max(1, self.stride(step)))
                return offset + n, card.index, n + 1, cycle + 1
            offset += card.step.count
