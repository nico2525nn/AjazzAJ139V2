import json
import os
import sys
import tempfile
import types
import unittest


def _stub_missing(name, **attrs):
    try:
        __import__(name)
    except ImportError:
        module = types.ModuleType(name)
        for key, value in attrs.items():
            setattr(module, key, value)
        sys.modules[name] = module


class _StubCTk:
    pass


_stub_missing(
    "customtkinter",
    CTk=_StubCTk,
    set_appearance_mode=lambda *a, **k: None,
    set_default_color_theme=lambda *a, **k: None,
)
_stub_missing("pystray")
_stub_missing("hid")

import ui_app  # noqa: E402


def _fake_app(tmpdir):
    app = object.__new__(ui_app.AjazzApp)
    app.config_file = os.path.join(tmpdir, "settings.json")
    app.macro_meta_file = os.path.join(tmpdir, "macro_metadata.json")
    app._macro_metadata = {"names": {}}
    app._startup_warnings = []
    app.lang = "ja"
    app.theme_name = "dark"
    return app


class DataFileTests(unittest.TestCase):
    def test_corrupt_macro_metadata_is_backed_up_not_overwritten(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            app = _fake_app(tmpdir)
            with open(app.macro_meta_file, "w", encoding="utf-8") as f:
                f.write("{broken json")
            app._load_macro_metadata()
            self.assertEqual(app._macro_metadata, {"names": {}})
            self.assertTrue(app._startup_warnings)
            self.assertFalse(os.path.exists(app.macro_meta_file))
            with open(app.macro_meta_file + ".bak", encoding="utf-8") as f:
                self.assertEqual(f.read(), "{broken json")
            # A later save must not clobber the backup.
            app._macro_metadata = {"names": {"0": "New"}}
            app._save_macro_metadata()
            with open(app.macro_meta_file + ".bak", encoding="utf-8") as f:
                self.assertEqual(f.read(), "{broken json")
            with open(app.macro_meta_file, encoding="utf-8") as f:
                self.assertEqual(json.load(f), {"names": {"0": "New"}})

    def test_valid_macro_metadata_loads(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            app = _fake_app(tmpdir)
            with open(app.macro_meta_file, "w", encoding="utf-8") as f:
                json.dump({"names": {"1": "Burst"}}, f)
            app._load_macro_metadata()
            self.assertEqual(app._macro_metadata["names"], {"1": "Burst"})
            self.assertEqual(app._startup_warnings, [])

    def test_corrupt_settings_fall_back_with_backup(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            app = _fake_app(tmpdir)
            with open(app.config_file, "w", encoding="utf-8") as f:
                f.write("not json")
            app._load_app_settings()
            self.assertEqual((app.lang, app.theme_name), ("ja", "dark"))
            self.assertTrue(os.path.exists(app.config_file + ".bak"))


if __name__ == "__main__":
    unittest.main()
