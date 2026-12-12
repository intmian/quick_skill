"""One grammar and one clock for the editor, the preview and the player."""

import random
import re
from dataclasses import dataclass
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


@dataclass(frozen=True)
class Step:
    keys: Tuple[str, ...]
    ms: Optional[int] = None

    @property
    def label(self):
        if not self.keys:
            return f"等待{self.ms}ms"
        return label(self.keys) + (f"@{self.ms}ms" if self.ms is not None else "")


@dataclass(frozen=True)
class Timing:
    interval: int = 80
    hold: int = 10
    jitter: bool = False


@dataclass(frozen=True)
class Slot:
    step: Step
    start: int
    end: int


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
    """Return source spans so the editor can select an entire chord."""
    return re.finditer(r"[^\s+]+(?:\s*\+\s*[^\s+]+)*", text)


def parse(text):
    if len(text) > 65536:
        raise ValueError("按键序列过长")
    compact = " ".join(text.split())
    tokens = compact.replace(" +", "+").replace("+ ", "+").split()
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


def timeline(steps, timing, *, live=False):
    def vary(ms, low, high):
        if live and timing.jitter and ms:
            return max(1, round(ms * random.uniform(low, high)))
        return ms

    now = 0
    slots = []
    for step in steps:
        if not step.keys:
            length = vary(step.ms, 0.95, 1.051)
            advance = length
        elif step.ms is not None:
            length = advance = vary(step.ms, 0.99, 1.01)
        else:
            length = vary(timing.hold, 0.952, 1.05)
            advance = max(length, vary(timing.interval, 0.82, 1.19))
        slots.append(Slot(step, now, now + length))
        now += advance
    return tuple(slots)
