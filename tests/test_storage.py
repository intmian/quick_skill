import json
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from quickskill.storage import Store, compile_profile, merge, options, read, timing

LEGACY = {
    "中文方案": [
        {"trigger_key": "MRight", "sequence": ["上", chr(96) + "300", "rp10", "x1"], "other": 23}
    ]
}


class StorageTests(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.path = Path(temp.name)
        self.store = Store(self.path)

    def test_old_and_new_settings(self):
        self.assertEqual(list(self.path.iterdir()), [])
        self.assertFalse(timing(self.store.settings).jitter)
        self.store.config.write_text('{"key_interval":0.2,"key_up_interval":0.02}', encoding="utf-8")
        t = timing(Store(self.path).settings)
        self.assertEqual((t.interval, t.hold, t.jitter), (200, 20, True))
        self.store.configure({"toggle": "ctrl+x1", "target": "Notepad.exe", "updates": True})
        self.assertEqual(Store(self.path).settings, self.store.settings)
        for values in [
            {"key_interval": -1},
            {"key_up_interval": float("nan")},
            {"key_interval": True},
            {"toggle": "z"},
            {"toggle": "f12"},
            {"target": "*"},
            {"updates": 1},
        ]:
            with self.subTest(values=values), self.assertRaises(ValueError):
                options(values)

    def test_backup_and_legacy_read(self):
        original = json.dumps(LEGACY).encode()
        self.store.macros.write_bytes(original)
        store = Store(self.path)
        self.assertEqual(store.profiles, LEGACY)
        compile_profile(store.profiles["中文方案"])
        self.assertEqual(store.macros.read_bytes(), original)
        store.save({**store.profiles, "new": []})
        self.assertEqual(self.store.macros.with_suffix(".json.bak").read_bytes(), original)
        self.assertEqual(Store(self.path).profiles, store.profiles)
        self.assertIn("中文方案", store.macros.read_text(encoding="utf-8"))

    def test_non_destructive_failure(self):
        self.store.save(LEGACY)
        with (
            patch("quickskill.storage.os.replace", side_effect=PermissionError),
            self.assertRaises(PermissionError),
        ):
            self.store.save({"other": []})
        self.assertEqual(self.store.profiles, LEGACY)
        self.assertEqual(read(self.store.macros), LEGACY)
        self.assertEqual(list(self.path.iterdir()), [self.store.macros])

    def test_corruption_is_not_overwritten(self):
        for data in (b"{bad", b'{"n":[],"n":[]}', b"[]", b'{"n":[{}]}', b'{"n":1}', b"\xff"):
            self.store.macros.write_bytes(data)
            with self.subTest(data=data), self.assertRaises(ValueError):
                Store(self.path)
            self.assertEqual(self.store.macros.read_bytes(), data)

    def test_import_never_overwrites(self):
        result = merge(LEGACY, LEGACY)
        self.assertEqual(list(result), ["中文方案", "中文方案 (2)"])
        with self.assertRaises(ValueError):
            merge(LEGACY, {"ok": [], "bad": [{"trigger_key": "a", "sequence": ["foo"]}]})
        self.assertEqual(list(LEGACY), ["中文方案"])

    def test_import_conflict_rejects_entire_batch(self):
        source = {"new": [], "a": [{"trigger_key": "f8", "sequence": ["x"]}]}
        with self.assertRaisesRegex(ValueError, "监听开关"):
            merge(LEGACY, source, "F8")
        self.assertEqual(list(LEGACY), ["中文方案"])
