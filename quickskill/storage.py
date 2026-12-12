"""Portable v1-compatible files. Read-only until an explicit edit."""

import json
import math
import os
import tempfile
from pathlib import Path

from .sequence import Timing, parse, trigger

DEFAULTS = {
    "key_interval": 0.08,
    "key_up_interval": 0.01,
    "toggle": "",
    "target": "",
    "jitter": False,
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


def replace(path, data):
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
        replace(path.with_suffix(".json.bak"), old)
    replace(path, data)


def timing(settings):
    def ms(key):
        seconds = settings[key]
        if type(seconds) not in (int, float) or not 0 <= seconds <= 60 or not math.isfinite(seconds):
            raise ValueError(f"setting.json 中的 {key} 应为 0 到 60 秒")
        return round(seconds * 1000)

    return Timing(ms("key_interval"), ms("key_up_interval"), settings["jitter"])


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
                or not all(isinstance(k, str) for k in item["sequence"])
                or not isinstance(item.get("name", ""), str)
            ):
                raise ValueError(f"「{name}」第 {i} 条需要触发键和按键列表")
    return data


def compile_item(item, others=(), toggle=""):
    keys = trigger(item["trigger_key"])
    if toggle and frozenset(trigger(toggle)) == frozenset(keys):
        raise ValueError("触发键与监听开关冲突")
    for other in others:
        try:
            existing = trigger(other["trigger_key"])
        except ValueError:
            continue  # allow repairing individual invalid v1 entries
        if set(keys) == set(existing):
            raise ValueError("方案中已使用此触发键，请换一个")
    return keys, parse(" ".join(item["sequence"]))


def compile_profile(items, toggle=""):
    if not items:
        raise ValueError("先添加一条宏，再开始监听")
    bindings = {}
    for i, item in enumerate(items, 1):
        try:
            keys, steps = compile_item(item, toggle=toggle)
            key = frozenset(keys)
            if key in bindings:
                raise ValueError("重复的触发键")
            bindings[key] = steps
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
