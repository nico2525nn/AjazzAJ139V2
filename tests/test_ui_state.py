import unittest

from ajazz_mouse import (
    ACTION_PRESS,
    EVENT_TYPE_KEYBOARD,
    MacroEvent,
    MacroProfile,
    MouseKeyBinding,
    decode_macro_profiles,
    encode_macro_profiles,
)
from constants import KEYBOARD_EVENT_CHOICES, KEYBOARD_NAME_TO_CODE
import ui_app
from ui_helpers import clone_binding, resolve_binding_name, resolve_macro_event_name


class _FakeApp:
    def __init__(self):
        self._macro_metadata = {"names": {}}


class UiStateTests(unittest.TestCase):
    def test_keyboard_choices_include_extended_function_keys(self):
        self.assertEqual(KEYBOARD_NAME_TO_CODE["F13"], 104)
        self.assertEqual(KEYBOARD_NAME_TO_CODE["F24"], 115)
        self.assertIn("F24", KEYBOARD_EVENT_CHOICES)

    def test_merge_macro_names_prefers_local_display_name(self):
        app = _FakeApp()
        app._macro_metadata = {"names": {"1": "Burst Fire"}}
        source_profiles = [
            MacroProfile(slot=0, name="Macro 1"),
            MacroProfile(
                slot=1,
                name="Macro 2",
                list=[MacroEvent(name="A", code=4, type=EVENT_TYPE_KEYBOARD, action=ACTION_PRESS, delay=0)],
            ),
        ]

        merged = ui_app.AjazzApp._merge_macro_names(app, source_profiles)

        self.assertEqual(merged[0].name, "Macro 1")
        self.assertEqual(merged[1].name, "Burst Fire")
        merged[1].list.append(
            MacroEvent(name="B", code=5, type=EVENT_TYPE_KEYBOARD, action=ACTION_PRESS, delay=0)
        )
        self.assertEqual(len(source_profiles[1].list), 1)

    def test_binding_names_use_macro_profile_names(self):
        profiles = [MacroProfile(slot=index, name=f"Macro {index + 1}") for index in range(32)]
        profiles[1].name = "Rapid Tap"
        bindings = [
            MouseKeyBinding(index=0, name="", type=112, code1=1, code2=3, code3=2),
            MouseKeyBinding(index=1, name="", type=16, code1=0x05, code2=4, code3=0),
        ]

        named = [clone_binding(binding, name=resolve_binding_name(binding, profiles)) for binding in bindings]

        self.assertEqual(named[0].name, "Rapid Tap")
        self.assertEqual(named[1].name, "CTRL+ALT+A")

    def test_decoded_macro_profiles_merge_saved_names(self):
        app = _FakeApp()
        app._macro_metadata = {"names": {"0": "Saved Macro"}}
        device_profiles = [MacroProfile(slot=index, name=f"Macro {index + 1}") for index in range(32)]
        device_profiles[0].list = [
            MacroEvent(name="A", code=4, type=EVENT_TYPE_KEYBOARD, action=ACTION_PRESS, delay=0),
        ]

        decoded = decode_macro_profiles(encode_macro_profiles(device_profiles), resolve_macro_event_name)
        merged = ui_app.AjazzApp._merge_macro_names(app, decoded)

        self.assertEqual(merged[0].name, "Saved Macro")
        self.assertEqual(len(merged[0].list), 1)


if __name__ == "__main__":
    unittest.main()
