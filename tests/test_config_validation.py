"""Offline contract tests: no Office installation or real presentation needed."""

import copy
import importlib.util
import io
import os
import tempfile
import unittest
from contextlib import redirect_stderr, redirect_stdout
from pathlib import Path
from unittest.mock import patch

from ruamel.yaml import YAML
from multippt import config


ROOT = Path(__file__).resolve().parents[1]
SPEC = importlib.util.spec_from_file_location("validate_config", ROOT / "tools" / "validate_config.py")
validator = importlib.util.module_from_spec(SPEC)
SPEC.loader.exec_module(validator)


def fixture_show():
    return {
        "name": "yes",
        "runtime": {"mode": "simulate"},
        "channels": {
            "A": {"name": "on", "deck": "slides/a.pptx", "displayId": "DISPLAY-A", "slides": {
                "intro": {"slideId": 256, "shapes": {"button": {"shapeId": 7}}},
                "detail": {"slideId": 257}}},
            "B": {"name": "B", "deck": "slides/b.pptx", "displayId": "DISPLAY-B", "slides": {"intro": {"slideId": 256}}}},
        "rules": [{"when": {"type": "shapeTriggered", "channel": "A", "slide": "intro", "shape": "button"},
                   "conditions": [{"channel": "B", "slide": "intro"}],
                   "actions": [{"type": "gotoSlide", "channel": "A", "slide": "detail"},
                               {"type": "gotoClick", "channel": "B", "slide": "intro", "clickIndex": 1}]}]}


def minimal_show():
    return {"channels": {
        "A": {"deck": "a.pptx", "slides": {"intro": {"slideId": 256}}}},
        "rules": [{"when": {"type": "slideEntered", "channel": "A", "slide": "intro"},
                   "actions": [{"type": "gotoSlide", "channel": "A", "slide": "intro"}]}]}


class ConfigValidationTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.base = Path(self.temp.name)
        self.show_path = self.base / "show.yaml"

    def write(self, value, path=None):
        path = path or self.show_path
        path.parent.mkdir(parents=True, exist_ok=True)
        with path.open("w", encoding="utf-8") as stream:
            YAML(typ="safe", pure=True).dump(value, stream)
        return path

    def run_cli(self, show=None, path=None):
        if show is not None:
            self.write(show, path or self.show_path)
        arguments = [str(path or self.show_path)]
        stdout, stderr = io.StringIO(), io.StringIO()
        with redirect_stdout(stdout), redirect_stderr(stderr):
            result = validator.main(arguments)
        return result, stdout.getvalue() + stderr.getvalue()

    def assert_invalid(self, show, fragment):
        code, output = self.run_cli(show)
        self.assertEqual(code, 1, output)
        self.assertIn(fragment, output)

    def test_valid_self_and_bidirectional_rules_without_master(self):
        show = fixture_show()
        reverse = copy.deepcopy(show["rules"][0])
        reverse.update(when={"type": "slideEntered", "channel": "B", "slide": "intro"})
        show["rules"].append(reverse)
        show["rules"].append(copy.deepcopy(reverse))
        code, output = self.run_cli(show)
        self.assertEqual(code, 0, output)
        self.assertIn("resource-not-verified", output)

    def test_yaml_12_plain_yes_on_and_builtin_string_tag(self):
        self.write(fixture_show())
        text = self.show_path.read_text(encoding="utf-8")
        text = text.replace("'yes'", "yes").replace('"yes"', "yes")
        text = text.replace("'on'", "on").replace('"on"', "on")
        self.show_path.write_text(text, encoding="utf-8")
        loaded = validator.load_yaml(self.show_path)
        self.assertEqual(loaded["name"], "yes")
        self.assertEqual(loaded["channels"]["A"]["name"], "on")
        self.assertEqual(self.run_cli()[0], 0)
        self.show_path.write_text(text.replace("name: yes", "name: !!str yes"), encoding="utf-8")
        self.assertEqual(self.run_cli()[0], 0)

    def test_unknown_references_in_events_conditions_and_actions(self):
        edits = [(("when",), "channel", "missing", "unknown channel"),
                 (("when",), "slide", "missing", "unknown slide"),
                 (("when",), "shape", "missing", "unknown shape"),
                 (("conditions", 0), "channel", "missing", "unknown channel"),
                 (("actions", 0), "slide", "missing", "unknown slide")]
        for route, key, value, message in edits:
            with self.subTest(route=route, key=key):
                show = fixture_show()
                item = show["rules"][0]
                for part in route:
                    item = item[part]
                item[key] = value
                self.assert_invalid(show, message)

    def test_duplicate_semantic_ids(self):
        show = fixture_show()
        show["channels"]["A"]["slides"]["detail"]["slideId"] = 256
        self.assert_invalid(show, "duplicate slideId")
        show = fixture_show()
        show["channels"]["A"]["slides"]["intro"]["shapes"]["another"] = {"shapeId": 7}
        self.assert_invalid(show, "duplicate shapeId")

    def test_schema_rejects_unknown_fields_types_and_boolean_ids(self):
        edits = [((), "masterChannel", "A"), ((), "schemaVersion", "0.2"),
                 ((), "id", "removed-show-id"), ((), "showId", "removed-show-id"),
                 ((), "bindings", {"A": {"displayId": "DISPLAY-A"}}),
                 ((), "kind", "multippt.show"), ((), "execution", {"maxActionsPerChain": 64}),
                 ((), "$schema", "https://invalid.example/no-network.schema"),
                 (("runtime",), "seconds", 10), (("runtime",), "mode", "live"),
                 (("rules", 0), "id", "removed-rule-id"),
                 (("channels", "A"), "deckOverride", "a.pptx"),
                 (("rules", 0, "when"), "type", "animationEnded"),
                 (("rules", 0, "actions", 0), "type", "executeCommand"),
                 (("channels", "A", "slides", "intro"), "slideId", True),
                 (("channels", "A", "slides", "intro", "shapes", "button"), "shapeId", False),
                 (("rules", 0, "actions", 1), "clickIndex", True)]
        for route, key, value in edits:
            with self.subTest(route=route, key=key):
                show = fixture_show()
                item = show
                for part in route:
                    item = item[part]
                item[key] = value
                self.assert_invalid(show, "ERROR:")

    def test_invalid_yaml_reports_line_and_column(self):
        for content in ("name: first\nname: second\n", "root:\n  first: 1\n second: 2\n"):
            with self.subTest(content=content):
                self.show_path.write_text(content, encoding="utf-8")
                code, output = self.run_cli()
                self.assertEqual(code, 1, output)
                self.assertIn("line", output)
                self.assertIn("column", output)

    def test_yaml_restricted_features_and_nonfinite_values(self):
        cases = ["name: &label hi\n", "name: *missing\n", "name: !custom hi\n",
                 "name: !!binary aGk=\n", "name: 2026-11-16\n", "1: name\n",
                 "value: {<<: {name: merged}}\n", "%YAML 1.1\n---\nname: hi\n",
                 "name: hi\n---\nname: second\n", "name: .nan\n", "name: .inf\n",
                 "name: -.inf\n", "name: 1e999\n", "name: !!int abc\n", "name: !!float abc\n",
                 "name: !!bool nope\n", "name: !!int ''\n"]
        for content in cases:
            with self.subTest(content=content):
                self.show_path.write_text(content, encoding="utf-8")
                code, output = self.run_cli()
                self.assertEqual(code, 1, output)
                self.assertNotIn("TOOL ERROR", output)

    def test_only_yaml_extensions_and_input_schema_cannot_fetch_remote(self):
        show = fixture_show()
        show["$schema"] = "https://invalid.example/no-network.schema"
        code, output = self.run_cli(show)
        self.assertEqual(code, 1, output)
        self.assertIn("$schema", output)
        del show["$schema"]
        code, output = self.run_cli(show, path=self.base / "show.json")
        self.assertEqual(code, 1, output)
        self.assertIn("only .yaml/.yml", output)
        code, output = self.run_cli(show, path=self.base / "show.yml")
        self.assertEqual(code, 0, output)
        with redirect_stderr(io.StringIO()), self.assertRaises(SystemExit) as error:
            validator.main([str(self.show_path), "--machine", "removed.yaml"])
        self.assertEqual(error.exception.code, 2)
        with redirect_stderr(io.StringIO()), self.assertRaises(SystemExit) as error:
            validator.main([str(self.show_path), "--check-files"])
        self.assertEqual(error.exception.code, 2)

    def test_minimal_show_and_explicit_defaults_are_equivalent(self):
        omitted = minimal_show()
        (self.base / "a.pptx").touch()
        code, output = self.run_cli(omitted)
        self.assertEqual(code, 0, output)
        explicit = copy.deepcopy(omitted)
        explicit["runtime"] = {"mode": "normal"}
        explicit["rules"][0].update(enabled=True, priority=0, acceptLinkedEvents=False, conditions=[])
        explicit["rules"][0]["actions"][0]["resetAnimations"] = True
        self.assertEqual(validator.normalize_show(omitted), validator.normalize_show(explicit))
        normalized = validator.normalize_show(omitted)
        self.assertFalse({"id", "showId", "bindings", "kind", "schemaVersion", "$schema", "execution", "name"} & set(normalized))
        self.assertNotIn("name", normalized["channels"]["A"])
        self.assertNotIn("displayId", normalized["channels"]["A"])
        self.assertNotIn("playback", normalized["channels"]["A"])
        self.assertNotIn("id", normalized["rules"][0])

    def test_normalization_preserves_explicit_values_and_input(self):
        show = fixture_show()
        rule = show["rules"][0]
        rule.update(enabled=False, priority=-5, acceptLinkedEvents=True)
        rule["actions"][0]["resetAnimations"] = False
        before_show = copy.deepcopy(show)
        normalized = validator.normalize_show(show)
        self.assertEqual(normalized["rules"][0], rule)
        self.assertEqual(show, before_show)
        normalized["channels"]["A"]["slides"]["intro"]["slideId"] = 999
        normalized["channels"]["A"]["displayId"] = "changed"
        self.assertEqual(show, before_show)
        code, output = self.run_cli(show)
        self.assertEqual(code, 0, output)

    def test_engine_defaults_inheritance_and_channel_override(self):
        show = fixture_show()
        defaulted = validator.normalize_show(show)
        self.assertEqual(defaulted["engine"], "powerpoint")
        self.assertTrue(all(channel["engine"] == "powerpoint" for channel in defaulted["channels"].values()))
        explicit = copy.deepcopy(defaulted)
        self.assertEqual(defaulted, validator.normalize_show(explicit))
        show["engine"] = "wps"
        show["channels"]["A"]["engine"] = "powerpoint"
        normalized = validator.normalize_show(show)
        self.assertEqual(normalized["channels"]["A"]["engine"], "powerpoint")
        self.assertEqual(normalized["channels"]["B"]["engine"], "wps")
        code, output = self.run_cli(show)
        self.assertEqual(code, 0, output)

    def test_null_is_not_a_default(self):
        for route, field in [((), "name"), (("channels", "A"), "name"),
                             ((), "runtime"), (("runtime",), "mode"),
                             (("runtime",), "script"), (("runtime",), "log"),
                             (("channels", "A"), "displayId"), (("channels", "A"), "playback"),
                             ((), "engine"), (("channels", "A"), "engine"),
                             (("rules", 0), "enabled"), (("rules", 0), "priority"),
                             (("rules", 0), "acceptLinkedEvents"), (("rules", 0), "conditions"),
                             (("rules", 0, "actions", 0), "resetAnimations")]:
            with self.subTest(route=route, field=field):
                show = fixture_show()
                item = show
                for part in route:
                    item = item[part]
                item[field] = None
                self.assert_invalid(show, "ERROR:")

    def test_deck_windows_and_relative_path_policy(self):
        for filename in ("C:a.pptx", "/a.pptx", "\\a.pptx", "//host/a.pptx",
                         "https://host/a.pptx", "file:///a.pptx", "bad\x00/a.pptx", "1:/a.pptx"):
            with self.subTest(filename=filename):
                show = fixture_show()
                show["channels"]["A"]["deck"] = filename
                self.assert_invalid(show, "relative path")
        for filename in ("../slides/a.pptx", "..\\slides\\a.pptx", "slides/a.pptx", "slides\\a.pptx",
                         "C:/slides/a.pptx", "C:\\slides\\a.pptx", "\\\\host\\share\\a.pptx", "//host/share/a.pptx"):
            with self.subTest(filename=filename):
                show = fixture_show()
                show["channels"]["A"]["deck"] = filename
                code, output = self.run_cli(show)
                self.assertEqual(code, 0, output)

    def test_channel_display_can_be_omitted_or_shared(self):
        show = fixture_show()
        show["channels"]["B"]["displayId"] = "DISPLAY-A"
        self.assertEqual(self.run_cli(show)[0], 0)
        del show["channels"]["A"]["displayId"]
        self.assertEqual(self.run_cli(show)[0], 0)
        normalized = validator.normalize_show(show)
        self.assertNotIn("displayId", normalized["channels"]["A"])
        self.assertEqual(normalized["channels"]["B"]["displayId"], "DISPLAY-A")

    def test_check_files_resolution_and_file_existence_only(self):
        show = fixture_show()
        show["runtime"]["mode"] = "normal"
        self.show_path = self.base / "show-dir" / "show.yaml"
        code, output = self.run_cli(show)
        self.assertEqual(code, 1, output)
        self.assertIn("does not exist", output)
        simulated = copy.deepcopy(show)
        simulated["runtime"]["mode"] = "simulate"
        self.assertEqual(self.run_cli(simulated)[0], 0)
        a_file = self.show_path.parent / "slides" / "a.pptx"
        a_file.parent.mkdir(parents=True, exist_ok=True)
        a_file.write_bytes(b"not a real presentation")
        b_file = self.show_path.parent / "slides" / "b.pptx"
        b_file.parent.mkdir(parents=True, exist_ok=True)
        b_file.write_bytes(b"")
        elsewhere = self.base / "unrelated-working-directory"
        elsewhere.mkdir()
        previous_cwd = Path.cwd()
        try:
            os.chdir(str(elsewhere))
            for filename in ("slides/b.pptx", "slides\\b.pptx", str(b_file)):
                show["channels"]["B"]["deck"] = filename
                code, output = self.run_cli(show)
                self.assertEqual(code, 0, output)
                self.assertIn("contents were not inspected", output)
                self.assertIn("resource-not-verified", output)
        finally:
            os.chdir(str(previous_cwd))

    def test_load_show_file_checks_follow_mode_unless_explicitly_overridden(self):
        for mode in (None, "normal", "rehearsal", "simulate"):
            with self.subTest(mode=mode):
                show = minimal_show()
                if mode is not None:
                    show["runtime"] = {"mode": mode}
                self.write(show)
                if mode == "simulate":
                    self.assertEqual(config.load_show(self.show_path)["runtime"]["mode"], "simulate")
                else:
                    with self.assertRaisesRegex(config.DataError, "does not exist"):
                        config.load_show(self.show_path)
                self.assertEqual(config.load_show(self.show_path, check_files=False)["runtime"]["mode"],
                                 mode or "normal")
                with self.assertRaisesRegex(config.DataError, "does not exist"):
                    config.load_show(self.show_path, check_files=True)

    def test_playback_overrides_preserve_explicit_values_without_defaults(self):
        settings = {"showType": "window2", "loop": False, "timings": False,
                    "animations": False, "narration": False, "presenterView": False, "scrollbar": False}
        show = fixture_show()
        show["channels"]["A"]["playback"] = settings
        before = copy.deepcopy(show)
        self.assertEqual(self.run_cli(show)[0], 0)
        normalized = validator.normalize_show(show)
        self.assertEqual(normalized["channels"]["A"]["playback"], settings)
        self.assertNotIn("playback", normalized["channels"]["B"])
        self.assertEqual(show, before)
        for show_type in ("speaker", "window", "kiosk", "window2"):
            with self.subTest(showType=show_type):
                show["channels"]["A"]["playback"] = {"showType": show_type}
                self.assertEqual(self.run_cli(show)[0], 0)
                self.assertEqual(validator.normalize_show(show)["channels"]["A"]["playback"],
                                 {"showType": show_type})
        for field, value in (("showType", "fullscreen"), ("timings", "inherit"), ("loop", 1),
                             ("animations", None), ("unknownSetting", True)):
            with self.subTest(field=field, value=value):
                show["channels"]["A"]["playback"] = {field: value}
                self.assert_invalid(show, "ERROR:")

    def test_runtime_paths_share_local_path_policy_and_yaml_directory(self):
        invalid = ("https://host/run.txt", "file:///run.txt", "C:run.txt", "/run.txt",
                   "\\run.txt", "bad\x00run.txt", "//host/run.txt", "")
        for field in ("script", "log"):
            for filename in invalid:
                with self.subTest(field=field, filename=filename):
                    show = fixture_show()
                    show["runtime"][field] = filename
                    self.assert_invalid(show, "ERROR:")
                    with self.assertRaises(config.DataError):
                        config.resolve_show_path(self.show_path, filename)
            for filename in ("../run.txt", "..\\run.txt", "C:/shows/run.txt", "C:\\shows\\run.txt",
                             "\\\\host\\share\\run.txt", "//host/share/run.txt"):
                with self.subTest(field=field, filename=filename):
                    show = fixture_show()
                    show["runtime"][field] = filename
                    self.assertEqual(self.run_cli(show)[0], 0)
        show = fixture_show()
        show["runtime"].update(script="commands\\run.txt", log="logs/session.log")
        self.write(show)
        elsewhere = self.base / "other-cwd"
        elsewhere.mkdir()
        previous_cwd = Path.cwd()
        try:
            os.chdir(str(elsewhere))
            paths = config.resolve_runtime_paths(show, self.show_path)
            self.assertEqual(paths, {"script": self.base / "commands" / "run.txt",
                                     "log": self.base / "logs" / "session.log"})
            self.assertEqual(config.resolve_decks(show, self.show_path)["A"],
                             self.base / "slides" / "a.pptx")
            self.assertEqual(config.resolve_runtime_paths(minimal_show(), self.show_path),
                             {"script": None, "log": None})
        finally:
            os.chdir(str(previous_cwd))

    def test_invalid_local_schema_is_tool_error_and_remote_refs_blocked(self):
        schema_dir = self.base / "schemas"
        schema_dir.mkdir()
        for schema in ({"type": "not-a-type"}, {"$ref": "https://invalid.example/schema"}):
            self.write(schema, schema_dir / "multippt-show.schema.yaml")
            with patch.object(validator, "SCHEMA_DIR", schema_dir):
                code, output = self.run_cli(fixture_show())
            self.assertEqual(code, 2, output)
            self.assertIn("TOOL ERROR", output)


if __name__ == "__main__":
    unittest.main()
