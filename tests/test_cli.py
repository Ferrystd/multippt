"""CLI lifecycle and routing tests; no Office or physical displays are used."""

import copy
import io
import os
import tempfile
import threading
import unittest
from contextlib import redirect_stderr, redirect_stdout
from pathlib import Path
from unittest.mock import patch

from ruamel.yaml import YAML
from multippt import cli
from multippt.models import Event, PlaybackError


def fixture_show():
    return {"engine": "powerpoint", "channels": {
        "A": {"deck": "a.pptx", "displayId": "A", "slides": {
            "intro": {"slideId": 256, "shapes": {"button": {"shapeId": 3}}},
            "detail": {"slideId": 257}}}}, "rules": []}


class FakeAdapter:
    def __init__(self):
        self.closed = 0
        self.poll_count = 0
        self.calls = []
        self.threads = []
        self.start_failure = None
        self.poll_failure = None

    def start(self):
        self.threads.append(threading.get_ident())
        if self.start_failure:
            raise self.start_failure
        return {"A": "intro"}

    def poll(self):
        self.threads.append(threading.get_ident())
        self.poll_count += 1
        if self.poll_failure:
            raise self.poll_failure
        return []

    def close(self):
        self.threads.append(threading.get_ident())
        self.closed += 1

    def navigate(self, channel, slide):
        self.threads.append(threading.get_ident())
        self.calls.append(("goto", channel, slide))
        return [Event("slideEntered", channel, slide)]

    def trigger(self, channel, slide, shape):
        self.threads.append(threading.get_ident())
        self.calls.append(("trigger", channel, slide, shape))
        return [Event("shapeTriggered", channel, slide, shape)]


class FakeEngine:
    def __init__(self):
        self.baseline = None
        self.events = []
        self.paused = False
        self.controls = []

    def set_baseline(self, pages):
        self.baseline = pages

    def handle(self, event):
        self.events.append(event)

    def set_paused(self, paused):
        self.paused = paused
        self.controls.append(("pause", paused))

    def set_channel(self, channel, **values):
        self.controls.append((channel, values))

    def status(self):
        return {"paused": self.paused, "channels": {
            "A": {"slide": "intro", "connected": True, "send": True, "receive": True}}}


class CliTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.base = Path(self.temp.name)
        self.adapter = FakeAdapter()
        self.engine = FakeEngine()
        self.output = io.StringIO()

    def call(self, arguments, script=None, runtime=None):
        show = copy.deepcopy(fixture_show())
        show["runtime"] = dict(runtime or {})
        if script is not None:
            script_path = self.base / "controls.txt"
            script_path.write_text(script, encoding="utf-8")
            show["runtime"]["script"] = str(script_path)
        with patch.object(cli, "_load_show", return_value=show) as load, \
                patch.object(cli, "_create_adapter", return_value=self.adapter), \
                patch.object(cli, "_create_engine", return_value=self.engine), \
                patch.object(cli.sys, "stdin", io.StringIO("")), \
                redirect_stdout(self.output), redirect_stderr(self.output):
            result = cli.main(arguments)
        return result, load

    def test_simulation_routes_controls_and_always_closes_on_script_eof(self):
        main_thread = threading.get_ident()
        code, load = self.call(["run", "show.yaml"],
                              "pause\nresume\nsend A off\nreceive A on\n"
                              "takeover A\nrelease A\ngoto A detail\n"
                              "trigger A intro button\nstatus\n", runtime={"mode": "simulate"})
        self.assertEqual(code, 0, self.output.getvalue())
        load.assert_called_once_with(Path("show.yaml"))
        self.assertEqual(self.adapter.closed, 1)
        self.assertEqual(self.engine.baseline, {"A": "intro"})
        self.assertEqual([event.type for event in self.engine.events], ["slideEntered", "shapeTriggered"])
        self.assertIn(("A", {"send": False, "receive": False}), self.engine.controls)
        self.assertIn(("A", {"send": True, "receive": True}), self.engine.controls)
        self.assertTrue(all(identity == main_thread for identity in self.adapter.threads))

    def test_native_trigger_is_rejected_without_fabricating_event(self):
        code, load = self.call(["run", "show.yaml"], "trigger A intro button\n")
        self.assertEqual(code, 1)
        load.assert_called_once_with(Path("show.yaml"))
        self.assertIn("native events cannot be fabricated", self.output.getvalue())
        self.assertEqual(self.engine.events, [])
        self.assertEqual(self.adapter.calls, [])
        self.assertEqual(self.adapter.closed, 1)

    def test_script_wait_keeps_polling_then_runs_following_command(self):
        code, _ = self.call(["run", "show.yaml"],
                            "wait 0.07\ngoto A detail\n", runtime={"mode": "simulate"})
        self.assertEqual(code, 0, self.output.getvalue())
        self.assertGreaterEqual(self.adapter.poll_count, 3)
        self.assertEqual(self.adapter.calls, [("goto", "A", "detail")])
        self.assertEqual(self.adapter.closed, 1)

    def test_closed_stdin_without_time_limit_ends_normally(self):
        code, _ = self.call(["run", "show.yaml"], runtime={"mode": "simulate"})
        self.assertEqual(code, 0, self.output.getvalue())
        self.assertEqual(self.adapter.closed, 1)

    def test_start_failure_closes_partially_started_adapter(self):
        self.adapter.start_failure = PlaybackError("cannot open a presentation")
        code, _ = self.call(["run", "show.yaml"], "quit\n")
        self.assertEqual(code, 2)
        self.assertEqual(self.adapter.closed, 1)
        self.assertEqual(self.adapter.poll_count, 0)

    def test_ctrl_c_closes_and_reports_interrupted_exit_status(self):
        self.adapter.poll_failure = KeyboardInterrupt()
        code, _ = self.call(["run", "show.yaml"], "wait 10\n", runtime={"mode": "simulate"})
        self.assertEqual(code, 130)
        self.assertEqual(self.adapter.closed, 1)

    def test_invalid_command_stops_script_before_following_command(self):
        code, _ = self.call(["run", "show.yaml"],
                            "goto A missing\ngoto A detail\n", runtime={"mode": "simulate"})
        self.assertEqual(code, 1)
        self.assertEqual(self.adapter.calls, [])
        self.assertEqual(self.adapter.closed, 1)

    def test_log_appends_plain_text_and_is_closed_after_run(self):
        log_path = self.base / "run.log"
        log_path.write_text("previous session\n", encoding="utf-8")
        code, _ = self.call(["run", "show.yaml"], "quit\n",
                            runtime={"mode": "simulate", "log": str(log_path)})
        self.assertEqual(code, 0)
        text = log_path.read_text(encoding="utf-8")
        self.assertTrue(text.startswith("previous session\n"))
        self.assertIn("session started", text)
        log_path.unlink()  # Also catches an unclosed Windows file handle.

    def log_input_files(self):
        show_path = self.base / "show.yaml"
        script_path = self.base / "controls.txt"
        first_deck = self.base / "slides" / "a.pptx"
        second_deck = self.base / "absolute-deck.pptx"
        first_deck.parent.mkdir()
        first_deck.write_bytes(b"first source presentation")
        second_deck.write_bytes(b"second source presentation")
        absolute_deck = str(second_deck).replace("'", "''")
        show_path.write_text(
            "channels:\n"
            "  A:\n    deck: 'slides\\a.pptx'\n    displayId: A\n"
            "    slides:\n      intro:\n        slideId: 256\n"
            "  B:\n    deck: '{}'\n    displayId: B\n"
            "    slides:\n      intro:\n        slideId: 256\n"
            "rules: []\n".format(absolute_deck), encoding="utf-8")
        script_path.write_text("quit\n", encoding="utf-8")
        files = (show_path, script_path, first_deck, second_deck)
        return files, {path: path.read_bytes() for path in files}

    def assert_log_conflict(self, files, originals, log_path):
        self.configure_runtime(files, originals, log=str(log_path))
        with patch.object(cli, "_create_adapter") as create, \
                redirect_stdout(self.output), redirect_stderr(self.output):
            code = cli.main(["run", str(files[0])])
        self.assertEqual(code, 1, self.output.getvalue())
        self.assertIn("log path conflicts", self.output.getvalue())
        create.assert_not_called()
        for path, original in originals.items():
            self.assertEqual(path.read_bytes(), original, str(path))

    def configure_runtime(self, files, originals, **fields):
        parser = YAML(typ="safe", pure=True)
        show = parser.load(files[0].read_text(encoding="utf-8"))
        show["runtime"] = dict(mode="simulate", script="controls.txt", **fields)
        with files[0].open("w", encoding="utf-8") as stream:
            parser.dump(show, stream)
        originals[files[0]] = files[0].read_bytes()

    def test_log_rejects_real_configuration_script_and_all_resolved_decks(self):
        files, originals = self.log_input_files()
        for target in files:
            with self.subTest(target=target):
                self.assert_log_conflict(files, originals, target)
        self.assert_log_conflict(files, originals, self.base / "slides" / ".." / "show.yaml")
        if os.name == "nt":
            self.assert_log_conflict(files, originals, Path(str(files[0]).swapcase()))

    def test_log_rejects_existing_hard_link_to_source_deck(self):
        files, originals = self.log_input_files()
        alias = self.base / "hardlink.log"
        try:
            os.link(str(files[2]), str(alias))
        except (OSError, NotImplementedError) as exc:
            self.skipTest("hard links unavailable: {}".format(exc))
        self.assert_log_conflict(files, originals, alias)
        self.assertEqual(alias.read_bytes(), originals[files[2]])

    def test_log_rejects_existing_symlink_to_configuration(self):
        files, originals = self.log_input_files()
        alias = self.base / "symlink.log"
        try:
            os.symlink(str(files[0]), str(alias))
        except (OSError, NotImplementedError) as exc:
            self.skipTest("symlinks unavailable: {}".format(exc))
        self.assert_log_conflict(files, originals, alias)

    def test_real_inputs_unchanged_with_normal_append_log_or_directory_error(self):
        files, originals = self.log_input_files()
        target = self.base / "session.log"
        target.write_text("older log\n", encoding="utf-8")
        arguments = ["run", str(files[0])]
        with redirect_stdout(self.output), redirect_stderr(self.output):
            self.configure_runtime(files, originals, log="session.log")
            self.assertEqual(cli.main(arguments), 0)
            self.configure_runtime(files, originals, log=str(self.base))
            self.assertEqual(cli.main(arguments), 2)
        self.assertTrue(target.read_text(encoding="utf-8").startswith("older log\n"))
        self.assertIn("session started", target.read_text(encoding="utf-8"))
        for path, original in originals.items():
            self.assertEqual(path.read_bytes(), original, str(path))

    def test_removed_flags_rejected_before_loading_or_starting_playback(self):
        options = [["run", "show.yaml", option] for option in ("--simulate", "--rehearsal")]
        options += [["run", "show.yaml", option, value] for option, value in (
            ("--script", "commands.txt"), ("--log", "run.log"), ("--seconds", "10"))]
        options.append(["validate", "show.yaml", "--check-files"])
        with patch.object(cli, "_load_show") as load:
            for arguments in options:
                with self.subTest(arguments=arguments), redirect_stderr(self.output):
                    with self.assertRaises(SystemExit) as caught:
                        cli.main(arguments)
                    self.assertEqual(caught.exception.code, 2)
            load.assert_not_called()
        self.assertEqual(self.adapter.closed, 0)

    def test_runtime_paths_are_relative_to_yaml_even_from_another_directory(self):
        files, originals = self.log_input_files()
        self.configure_runtime(files, originals, log="logs/session.log")
        other = self.base / "unrelated-cwd"
        other.mkdir()
        previous = Path.cwd()
        try:
            os.chdir(str(other))
            with redirect_stdout(self.output), redirect_stderr(self.output):
                self.assertEqual(cli.main(["run", str(files[0])]), 0, self.output.getvalue())
        finally:
            os.chdir(str(previous))
        self.assertTrue((self.base / "logs/session.log").is_file())
        self.assertFalse((other / "logs").exists())
        for path, original in originals.items():
            self.assertEqual(path.read_bytes(), original)

    def test_config_mode_selects_adapter_and_rehearsal_without_cli_override(self):
        args = cli.build_parser().parse_args(["run", str(self.base / "show.yaml")])
        for mode in (None, "normal", "rehearsal", "simulate"):
            with self.subTest(mode=mode):
                show = fixture_show()
                if mode is not None:
                    show["runtime"] = {"mode": mode}
                with patch("multippt.powerpoint.PowerPointAdapter") as native, \
                        patch("multippt.simulated.SimulatedAdapter") as simulated:
                    result = cli._create_adapter(show, args, None)
                    if mode == "simulate":
                        self.assertIs(result, simulated.return_value)
                        native.assert_not_called()
                    else:
                        self.assertIs(result, native.return_value)
                        self.assertEqual(native.call_args.kwargs["rehearsal"], mode == "rehearsal")
                        simulated.assert_not_called()

    def test_missing_configured_script_fails_before_adapter_or_log_creation(self):
        log_path = self.base / "must-not-be-created.log"
        code, _ = self.call(["run", "show.yaml"], runtime={
            "mode": "simulate", "script": str(self.base / "missing.txt"), "log": str(log_path)})
        self.assertEqual(code, 1)
        self.assertIn("cannot read command script", self.output.getvalue())
        self.assertEqual(self.adapter.closed, 0)
        self.assertFalse(log_path.exists())

    def test_read_only_commands_do_not_create_adapter(self):
        with patch.object(cli, "_load_show", return_value=fixture_show()), \
                patch.object(cli, "_create_adapter") as create, \
                patch.object(cli, "_enumerate_displays", return_value=[{
                    "id": "DISPLAY-A", "label": "Screen", "bounds": [0, 0, 1920, 1080], "primary": True}]), \
                patch.object(cli, "_inspect_deck", return_value={"path": "a.pptx", "slides": [{
                    "index": 1, "slideId": 256, "name": "Intro", "shapes": [{
                        "shapeId": 7, "name": "Button", "isTrigger": True}]}]}), \
                redirect_stdout(self.output):
            self.assertEqual(cli.main(["validate", "show.yaml"]), 0)
            self.assertEqual(cli.main(["screens"]), 0)
            self.assertEqual(cli.main(["inspect", "a.pptx"]), 0)
            create.assert_not_called()
        self.assertIn("resource-not-verified", self.output.getvalue())
        self.assertIn("slideId=256", self.output.getvalue())
        self.assertIn("shapeId=7", self.output.getvalue())


if __name__ == "__main__":
    unittest.main()
