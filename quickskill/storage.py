"""Portable v1-compatible files. Read-only until an explicit edit."""

import json
import math
import os
import tempfile
from dataclasses import asdict, replace
from pathlib import Path

from .sequence import (
    MAX_MS,
    MAX_REPEAT,
    MAX_STEPS,
    Jitter,
    Macro,
    Timing,
    parse_step,
    tokens_of,
    trigger,
)

DEFAULTS = {
    "key_interval": 0.08,
    "key_up_interval": 0.01,
    "toggle": "",
    "target": "",
    "jitter": False,
    "jitter_percent": asdict(Jitter()),
    "tray": True,
    "updates": False,
    "dark": False,
    "last_profile": "",
}


def unique_pairs(pairs):
    result = {}
    for name, value in pairs:
        if name in result:
            raise ValueError(f"重复字段「{name}」")
        result[name] = value
    return result


def read(path, default=None):
    try:
        data = path.read_bytes()
    except FileNotFoundError:
        if default is None:
            raise
        return default
    try:
        return json.loads(data.decode("utf-8-sig"), object_pairs_hook=unique_pairs)
    except (ValueError, RecursionError) as exc:
        raise ValueError(f"{path.name} 无法读取：{exc}") from exc


def atomic_replace(path, data):
    with tempfile.NamedTemporaryFile(dir=path.parent, delete=False) as file:
        temp = Path(file.name)
        try:
            file.write(data)
            file.flush()
            os.fsync(file.fileno())
        except Exception:
            file.close()
            temp.unlink(missing_ok=True)
            raise
    try:
        os.replace(temp, path)
    finally:
        temp.unlink(missing_ok=True)


def write(path, value):
    data = (json.dumps(value, ensure_ascii=False, indent=2, allow_nan=False) + "\n").encode()
    if path.exists():
        old = path.read_bytes()
        if old == data:
            return
        atomic_replace(path.with_suffix(".json.bak"), old)
    atomic_replace(path, data)


def integer(value, minimum, maximum, name):
    if type(value) is not int or not minimum <= value <= maximum:
        raise ValueError(f"{name}应为 {minimum} 到 {maximum} 的整数")
    return value


def percentages(data):
    if not isinstance(data, dict) or data.keys() - Jitter.__dataclass_fields__.keys():
        raise ValueError("时间浮动参数格式错误")
    return Jitter(**{k: integer(v, 0, 100, "浮动百分比") for k, v in data.items()})


def timing(settings):
    def ms(key):
        seconds = settings[key]
        if type(seconds) not in (int, float) or not 0 <= seconds <= 60 or not math.isfinite(seconds):
            raise ValueError(f"setting.json 中的 {key} 应为 0 到 60 秒")
        return round(seconds * 1000)

    return Timing(
        ms("key_interval"),
        ms("key_up_interval"),
        settings["jitter"],
        percentages(settings.get("jitter_percent", {})),
    )


def options(data):
    if not isinstance(data, dict):
        raise ValueError("setting.json 需要一个 JSON 对象")
    value = {**DEFAULTS, **data}
    if data and "jitter" not in data:
        value["jitter"] = True  # v1 always varied timings
    timing(value)
    if any(
        type(value[k]) is not type(DEFAULTS[k])
        for k in ("toggle", "target", "jitter", "updates", "tray", "dark", "last_profile")
    ):
        raise ValueError("setting.json 的开关或快捷键格式错误")
    if value["toggle"]:
        keys = trigger(value["toggle"])
        if len(keys) == 1 and not (keys[0].startswith("f") and keys[0][1:].isdigit()):
            raise ValueError("监听开关请用功能键（如 F8）或组合键")
    if value["target"] and (
        not value["target"].lower().endswith(".exe") or any(c in value["target"] for c in '/\\:*?"<>|')
    ):
        raise ValueError("前台限制请填进程名，例如 notepad.exe")
    return value


def validate(data):
    if not isinstance(data, dict):
        raise ValueError("quick.json 需要一个以方案名为键的 JSON 对象")
    for name, items in data.items():
        if not name.strip() or not isinstance(items, list):
            raise ValueError(f"无效方案「{name}」")
        for i, item in enumerate(items, 1):
            if (
                not isinstance(item, dict)
                or not isinstance(item.get("trigger_key"), str)
                or not isinstance(item.get("sequence"), list)
                or not all(
                    isinstance(k, str) or isinstance(k, dict) and isinstance(k.get("action"), str)
                    for k in item["sequence"]
                )
                or not isinstance(item.get("name", ""), str)
            ):
                raise ValueError(f"「{name}」第 {i} 条需要触发键和按键列表")
    return data


def action_tokens(sequence):
    # Old versions split on whitespace even inside "Ctrl + C".
    if all(isinstance(s, str) for s in sequence):
        text = " ".join(sequence)
        if len(text) > 65536:
            raise ValueError("按键序列过长")
        return tokens_of(text)
    return sequence


def decode_action(token):
    if isinstance(token, str):
        return parse_step(token)
    step = parse_step(token["action"])
    if not step.keys or token.keys() - {"action", "count", "gap_ms", "after_ms"}:
        raise ValueError("动作参数错误，等待不能重复")
    return replace(
        step,
        count=integer(token.get("count", 1), 1, MAX_REPEAT, "执行次数"),
        gap=integer(token.get("gap_ms", 100), 0, MAX_MS, "重复间隔"),
        after=integer(token["after_ms"], 0, MAX_MS, "后间隔") if "after_ms" in token else None,
    )


def encode_action(step):
    if step.count == 1 and step.after is None:
        return step.label
    result = {"action": step.label, "count": step.count, "gap_ms": step.gap}
    if step.after is not None:
        result["after_ms"] = step.after
    return result


def macro_options(item):
    mode = item.get("jitter_mode", "inherit")
    if mode not in ("inherit", "off", "custom"):
        raise ValueError("时间浮动模式错误")
    return Macro(
        (),
        integer(item.get("repeat_count", 1), 1, MAX_REPEAT, "轮数"),
        integer(item.get("repeat_interval_ms", 1000), 0, MAX_MS, "轮间隔"),
        mode,
        percentages(item.get("jitter_percent", {})),
        integer(item["key_interval_ms"], 0, MAX_MS, "本宏按下间隔")
        if "key_interval_ms" in item
        else None,
        integer(item["key_hold_ms"], 0, MAX_MS, "本宏默认按住") if "key_hold_ms" in item else None,
    )


def compile_macro(item):
    tokens = action_tokens(item["sequence"])
    if len(tokens) > MAX_STEPS:
        raise ValueError(f"最多支持 {MAX_STEPS} 个动作")
    steps = []
    for i, token in enumerate(tokens, 1):
        try:
            steps.append(decode_action(token))
        except ValueError as exc:
            raise ValueError(f"第 {i} 步：{exc}") from exc
    if not any(s.keys for s in steps):
        raise ValueError("请至少添加一个按键或鼠标动作")
    macro = replace(macro_options(item), steps=tuple(steps))
    if sum(s.count for s in macro.steps) * macro.rounds > 1_000_000:
        raise ValueError("单次触发展开后超过 100 万步，请减少重复次数或轮数")
    return macro


def validate_trigger(raw, others=(), toggle=""):
    keys = trigger(raw)
    if toggle and frozenset(trigger(toggle)) == frozenset(keys):
        raise ValueError("触发键与监听开关冲突")
    for other in others:
        try:
            existing = trigger(other["trigger_key"])
        except ValueError:
            continue  # allow repairing individual invalid v1 entries
        if set(keys) == set(existing):
            raise ValueError("方案中已使用此触发键，请换一个")
    return keys


def compile_item(item, others=(), toggle=""):
    return validate_trigger(item["trigger_key"], others, toggle), compile_macro(item)


def compile_profile(items, toggle=""):
    if not items:
        raise ValueError("先添加一条宏，再开始监听")
    bindings = {}
    for i, item in enumerate(items, 1):
        try:
            keys, macro = compile_item(item, toggle=toggle)
            key = frozenset(keys)
            if key in bindings:
                raise ValueError("重复的触发键")
            bindings[key] = macro
        except ValueError as exc:
            raise ValueError(f"第 {i} 条宏（{item['trigger_key']}）：{exc}") from exc
    return bindings


def merge(profiles, source, toggle=""):
    result = profiles.copy()
    for name, items in validate(source).items():
        if items:
            compile_profile(items, toggle)
        candidate = name
        n = 1
        while candidate in result:
            n += 1
            candidate = f"{name} ({n})"
        result[candidate] = items
    if not source:
        raise ValueError("文件中没有方案")
    return result


class Store:
    def __init__(self, folder):
        self.folder = Path(folder)
        self.macros = self.folder / "quick.json"
        self.config = self.folder / "setting.json"
        self.settings = options(read(self.config, {}))
        self.profiles = validate(read(self.macros, {})) or {"默认方案": []}

    def save(self, profiles):
        validate(profiles)
        write(self.macros, profiles)
        self.profiles = profiles

    def configure(self, changes):
        new = options({**self.settings, **changes})
        write(self.config, new)
        self.settings = new
