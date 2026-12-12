"""Windows low-level hooks on a dedicated message thread and SendInput output."""

import ctypes as c
import os
import threading
from contextlib import contextmanager
from ctypes import wintypes as w

from .sequence import VK

UINT, WORD, LONG = c.c_uint32, c.c_uint16, c.c_int32
PTR = c.c_size_t
KEYS = {v: k for k, v in VK.items()}
KEYS.update(
    {0xA0: "shift", 0xA1: "shift", 0xA2: "ctrl", 0xA3: "ctrl", 0xA4: "alt", 0xA5: "alt", 0x5C: "win"}
)
BUTTONS = {
    "MLeft": (2, 4, 0),
    "MRight": (8, 16, 0),
    "middle": (32, 64, 0),
    "x1": (128, 256, 1),
    "x2": (128, 256, 2),
}
CLICKS = {
    0x201: ("MLeft", True),
    0x202: ("MLeft", False),
    0x204: ("MRight", True),
    0x205: ("MRight", False),
    0x207: ("middle", True),
    0x208: ("middle", False),
}
EXTENDED = {
    "right",
    "left",
    "up",
    "down",
    "home",
    "end",
    "pageup",
    "pagedown",
    "delete",
    "insert",
    "win",
    "printscreen",
    "numlock",
    "divide",
}


class Keyboard(c.Structure):
    _fields_ = [("vk", WORD), ("scan", WORD), ("flags", UINT), ("time", UINT), ("extra", PTR)]


class Mouse(c.Structure):
    _fields_ = [
        ("x", LONG),
        ("y", LONG),
        ("data", UINT),
        ("flags", UINT),
        ("time", UINT),
        ("extra", PTR),
    ]


class Payload(c.Union):
    _fields_ = [("key", Keyboard), ("mouse", Mouse)]


class Input(c.Structure):
    _fields_ = [("type", UINT), ("data", Payload)]


class KeyHook(c.Structure):
    _fields_ = [("vk", UINT), ("scan", UINT), ("flags", UINT), ("time", UINT), ("extra", PTR)]


def packet(key, pressed, scan=0):
    if key in BUTTONS:
        down, up, data = BUTTONS[key]
        return Input(0, Payload(mouse=Mouse(0, 0, data, down if pressed else up, 0, 0)))
    flags = (0 if pressed else 2) | int(key in EXTENDED)
    # Scan codes distinguish cursor keys from the keypad. Pause needs its VK.
    if scan and key not in {"pause", "printscreen"}:
        flags |= 8
    return Input(1, Payload(key=Keyboard(VK[key], scan, flags, 0, 0)))


def decode(message, data):
    if message in (0x100, 0x101, 0x104, 0x105):
        if not data.flags & 0x10 and data.vk in KEYS:
            return KEYS[data.vk], message in (0x100, 0x104)
    elif not data.flags & 1:
        if message in (0x20B, 0x20C):
            return ("x1" if data.data >> 16 == 1 else "x2", message == 0x20B)
        return CLICKS.get(message)
    return None


class Windows:
    def __init__(self):
        self.user = c.WinDLL("user32", use_last_error=True)
        self.kernel = c.WinDLL("kernel32", use_last_error=True)
        self.timer = c.WinDLL("winmm")
        self.thread = None
        self.callback_type = c.WINFUNCTYPE(c.c_ssize_t, c.c_int, PTR, c.c_ssize_t)
        handle = c.c_void_p

        def bind(lib, name, result, *args):
            fn = getattr(lib, name)
            fn.argtypes, fn.restype = args, result

        bind(self.timer, "timeBeginPeriod", UINT, UINT)
        bind(self.timer, "timeEndPeriod", UINT, UINT)
        bind(self.user, "SendInput", UINT, UINT, c.POINTER(Input), c.c_int)
        bind(self.user, "MapVirtualKeyW", UINT, UINT, UINT)
        bind(self.user, "SetWindowsHookExW", handle, c.c_int, self.callback_type, handle, UINT)
        bind(self.user, "UnhookWindowsHookEx", w.BOOL, handle)
        bind(self.user, "CallNextHookEx", c.c_ssize_t, handle, c.c_int, PTR, c.c_ssize_t)
        bind(self.user, "GetMessageW", c.c_int, c.POINTER(w.MSG), handle, UINT, UINT)
        bind(self.user, "PeekMessageW", w.BOOL, c.POINTER(w.MSG), handle, UINT, UINT, UINT)
        bind(self.user, "PostThreadMessageW", w.BOOL, UINT, UINT, PTR, c.c_ssize_t)
        bind(self.user, "GetForegroundWindow", handle)
        bind(self.user, "WindowFromPoint", handle, w.POINT)
        bind(self.user, "GetWindowThreadProcessId", UINT, handle, c.POINTER(UINT))
        bind(self.kernel, "GetModuleHandleW", handle, w.LPCWSTR)
        bind(self.kernel, "GetCurrentThreadId", UINT)
        bind(self.kernel, "OpenProcess", handle, UINT, w.BOOL, UINT)
        bind(self.kernel, "QueryFullProcessImageNameW", w.BOOL, handle, UINT, w.LPWSTR, c.POINTER(UINT))
        bind(self.kernel, "CloseHandle", w.BOOL, handle)

    @contextmanager
    def precision_timer(self):
        # Use the finer wait resolution only during actual playback.
        active = self.timer.timeBeginPeriod(1) == 0
        try:
            yield
        finally:
            if active:
                self.timer.timeEndPeriod(1)

    def pid(self, window):
        pid = UINT()
        self.user.GetWindowThreadProcessId(window, c.byref(pid))
        return pid.value

    def foreground(self):
        return self.user.GetForegroundWindow()

    def allowed(self, window, target):
        pid = self.pid(window)
        if not pid or pid == os.getpid():
            return False
        if not target:
            return True
        process = self.kernel.OpenProcess(0x1000, False, pid)
        if not process:
            return False
        try:
            size = UINT(32768)
            path = c.create_unicode_buffer(size.value)
            if not self.kernel.QueryFullProcessImageNameW(process, 0, path, c.byref(size)):
                return False
            return os.path.basename(path.value).casefold() == target.casefold()
        finally:
            self.kernel.CloseHandle(process)

    def send(self, key, pressed):
        scan = self.user.MapVirtualKeyW(VK[key], 0) if key in VK else 0
        event = packet(key, pressed, scan)
        if self.user.SendInput(1, c.byref(event), c.sizeof(Input)) != 1:
            raise OSError(f"无法发送 {key}，请检查目标程序与本程序的权限是否一致")

    def listen(self, on_input, on_error):
        if self.thread and self.thread.is_alive():
            return
        ready = threading.Event()
        failures = []

        def run():
            hooks = []
            msg = w.MSG()
            self.thread_id = self.kernel.GetCurrentThreadId()
            self.user.PeekMessageW(c.byref(msg), None, 0, 0, 0)

            @self.callback_type
            def callback(code, message, address):
                try:
                    if code == 0 and message != 0x200:  # ignore mouse motion
                        is_mouse = message >= 0x200
                        data = (Mouse if is_mouse else KeyHook).from_address(address)
                        event = decode(message, data)
                        if event and is_mouse and event[1]:
                            window = self.user.WindowFromPoint(w.POINT(data.x, data.y))
                            if self.pid(window) == os.getpid():
                                event = None
                        if event:
                            on_input(*event)
                except Exception as exc:
                    on_error(str(exc))
                return self.user.CallNextHookEx(None, code, message, address)

            try:
                module = self.kernel.GetModuleHandleW(None)
                for kind in (13, 14):
                    hook = self.user.SetWindowsHookExW(kind, callback, module, 0)
                    if not hook:
                        raise c.WinError(c.get_last_error())
                    hooks.append(hook)
                ready.set()
                while True:
                    result = self.user.GetMessageW(c.byref(msg), None, 0, 0)
                    if result == 0:
                        break
                    if result == -1:
                        raise c.WinError(c.get_last_error())
            except Exception as exc:
                if ready.is_set():
                    on_error(str(exc))
                else:
                    failures.append(exc)
            finally:
                for hook in hooks:
                    self.user.UnhookWindowsHookEx(hook)
                ready.set()

        self.thread = threading.Thread(target=run, daemon=True)
        self.thread.start()
        ready.wait()
        if failures:
            raise failures[0]

    def unlisten(self):
        if self.thread and self.thread.is_alive():
            self.user.PostThreadMessageW(self.thread_id, 0x12, 0, 0)
            self.thread.join(timeout=2)
            if self.thread.is_alive():
                raise OSError("无法停止系统监听，请退出程序")
