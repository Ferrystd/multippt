"""Console controls; all playback and COM work stays on the main thread."""

import argparse
import math
import os
import queue
import shlex
import sys
import threading
import time
from datetime import datetime
from pathlib import Path

from .models import PlaybackError


POLL_INTERVAL = 0.02
_EOF = object()
HELP = """Commands:
  status                         Show channel state
  pause | resume                 Pause or resume linked actions
  send CHANNEL on|off            Enable or disable outgoing links
  receive CHANNEL on|off         Enable or disable incoming links
  takeover CHANNEL               Disable sending and receiving for manual control
  release CHANNEL                Enable sending and receiving again
  goto CHANNEL SLIDE             Navigate to a configured slide alias
  trigger CHANNEL SLIDE SHAPE    Simulate a shape trigger (runtime.mode: simulate only)
  wait SECONDS                   Keep polling while waiting
  help | quit
"""


class CommandError(ValueError):
    """A configuration or console command needs correction."""


class _InputFailure:
    def __init__(self, message):
        self.message = message


def build_parser():
    parser = argparse.ArgumentParser(prog="multippt", description="Coordinate presentations from one YAML show.")
    commands = parser.add_subparsers(dest="command", required=True)
    validate = commands.add_parser("validate", help="validate YAML without starting playback")
    validate.add_argument("show", type=Path)
    commands.add_parser("screens", help="list Windows display identifiers")
    inspect = commands.add_parser("inspect", help="read slide and shape IDs from a PPTX without Office")
    inspect.add_argument("deck", type=Path)
    run = commands.add_parser("run", help="run a show and accept text controls")
    run.add_argument("show", type=Path)
    return parser


def _load_show(path):
    from .config import DataError, ToolError, load_show
    try:
        return load_show(path)
    except DataError as exc:
        raise CommandError(str(exc)) from exc
    except ToolError as exc:
        raise RuntimeError(str(exc)) from exc


def _create_adapter(show, args, log):
    mode = show.get("runtime", {}).get("mode", "normal")
    if mode == "simulate":
        from .simulated import SimulatedAdapter
        return SimulatedAdapter(show)
    from .config import resolve_decks
    from .powerpoint import PowerPointAdapter
    return PowerPointAdapter(show, resolve_decks(show, args.show), rehearsal=mode == "rehearsal", log=log)


def _create_engine(show, adapter, log):
    from .engine import Engine
    return Engine(show, adapter, log=log)


def _enumerate_displays():
    from .screens import enumerate_displays
    return enumerate_displays()


def _inspect_deck(path):
    from .config import DataError
    from .inspection import inspect_deck
    try:
        return inspect_deck(path)
    except (DataError, PlaybackError) as exc:
        raise CommandError(str(exc)) from exc


def _check_log_target(log_path, show, show_path, script_path=None):
    """Protect inputs before opening the append-only log, including file aliases."""
    from .config import resolve_decks

    target = Path(log_path).resolve()
    protected = [("show configuration", Path(show_path))]
    if script_path is not None:
        protected.append(("command script", Path(script_path)))
    protected.extend(("PPT for channel {!r}".format(channel), path)
                     for channel, path in resolve_decks(show, show_path).items())
    for label, source in protected:
        source = Path(source).resolve()
        # normcase handles Windows case aliases; resolve handles relative paths
        # and symlinks. samefile additionally detects existing hard links.
        same = os.path.normcase(str(target)) == os.path.normcase(str(source))
        if not same:
            try:
                same = target.samefile(source)
            except (FileNotFoundError, NotADirectoryError):
                same = False
        if same:
            raise CommandError("log path conflicts with {}: {}".format(label, source))


class TextLog:
    """A permissive callback for adapter/scheduler log messages, not a config format."""

    def __init__(self, output):
        self.output = output

    def __call__(self, message, *details, **fields):
        if isinstance(message, dict):
            text = " ".join("{}={}".format(key, value) for key, value in message.items())
        else:
            text = str(message)
        if details:
            text += " " + " ".join(str(detail) for detail in details)
        if fields:
            text += " " + " ".join("{}={}".format(key, value) for key, value in fields.items())
        # Keep each event on one line even when an underlying exception is multiline.
        text = text.replace("\r", "\\r").replace("\n", "\\n")
        print("[{}] {}".format(datetime.now().astimezone().isoformat(timespec="seconds"), text),
              file=self.output, flush=True)


def _start_input_reader(stream, commands):
    def read_lines():
        try:
            while True:
                line = stream.readline()
                if not line:
                    commands.put(_EOF)
                    return
                commands.put(line)
        except Exception as exc:
            commands.put(_InputFailure(str(exc)))
    reader = threading.Thread(target=read_lines, name="multippt-console-input", daemon=True)
    reader.start()
    return reader


def _print_status(engine):
    status = engine.status()
    print("paused={}".format(status.get("paused", False)))
    for channel, state in status.get("channels", {}).items():
        print("{}: {}".format(channel, " ".join(
            "{}={}".format(key, state.get(key)) for key in ("slide", "connected", "send", "receive"))))


def _dispatch(line, show, engine, adapter, simulate):
    """Return (quit_requested, optional_wait_seconds)."""
    try:
        words = shlex.split(line, comments=True)
    except ValueError as exc:
        raise CommandError("invalid command: {}".format(exc)) from exc
    if not words:
        return False, None
    command, arguments = words[0].lower(), words[1:]
    counts = {"status": 0, "pause": 0, "resume": 0, "help": 0, "quit": 0,
              "send": 2, "receive": 2, "takeover": 1, "release": 1,
              "goto": 2, "trigger": 3, "wait": 1}
    if command not in counts:
        raise CommandError("unknown command {!r}; use help".format(command))
    if len(arguments) != counts[command]:
        raise CommandError("{} expects {} argument(s); use help".format(command, counts[command]))
    if command == "quit":
        return True, None
    if command == "help":
        print(HELP, end="")
    elif command == "status":
        _print_status(engine)
    elif command in ("pause", "resume"):
        engine.set_paused(command == "pause")
    elif command == "wait":
        try:
            seconds = float(arguments[0])
        except ValueError:
            raise CommandError("wait expects finite, non-negative seconds")
        if not math.isfinite(seconds) or seconds < 0:
            raise CommandError("wait expects finite, non-negative seconds")
        return False, seconds
    else:
        channel = arguments[0]
        if channel not in show["channels"]:
            raise CommandError("unknown channel {!r}".format(channel))
        if command in ("send", "receive"):
            if arguments[1].lower() not in ("on", "off"):
                raise CommandError("{} expects on or off".format(command))
            engine.set_channel(channel, **{command: arguments[1].lower() == "on"})
        elif command in ("takeover", "release"):
            enabled = command == "release"
            engine.set_channel(channel, send=enabled, receive=enabled)
        else:
            slide = arguments[1]
            if slide not in show["channels"][channel]["slides"]:
                raise CommandError("unknown slide alias {!r} in channel {!r}".format(slide, channel))
            if command == "trigger":
                if not simulate:
                    raise CommandError("trigger requires runtime.mode: simulate; native events cannot be fabricated")
                shape = arguments[2]
                if shape not in show["channels"][channel]["slides"][slide].get("shapes", {}):
                    raise CommandError("unknown shape alias {!r} on {}.{}".format(shape, channel, slide))
                events = adapter.trigger(channel, slide, shape)
            else:
                events = adapter.navigate(channel, slide)
            for event in events or []:
                engine.handle(event)
    return False, None


def _run(args):
    from .config import resolve_runtime_paths
    show = _load_show(args.show)
    mode = show.get("runtime", {}).get("mode", "normal")
    runtime_paths = resolve_runtime_paths(show, args.show)
    script_path, log_path = runtime_paths["script"], runtime_paths["log"]
    script = None
    if script_path is not None:
        try:
            script = iter(script_path.read_text(encoding="utf-8-sig").splitlines())
        except (OSError, UnicodeError, ValueError) as exc:
            raise CommandError("cannot read command script: {}".format(exc)) from exc
    log_file = None
    adapter = None
    outcome = 0
    try:
        if log_path is not None:
            _check_log_target(log_path, show, args.show, script_path)
            log_path.parent.mkdir(parents=True, exist_ok=True)
            log_file = log_path.open("a", encoding="utf-8")
        log = TextLog(log_file or sys.stdout)
        print("MultiPPT mode: {}".format(mode))
        adapter = _create_adapter(show, args, log)
        engine = _create_engine(show, adapter, log)
        baseline = adapter.start()
        engine.set_baseline(baseline)
        log("session started", mode=mode)
        commands = queue.Queue()
        interactive = script is None and sys.stdin.isatty()
        if script is None:
            _start_input_reader(sys.stdin, commands)
        if interactive:
            print(HELP, end="")
            print("multippt> ", end="", flush=True)
        wait_until = None
        while True:
            now = time.monotonic()
            # The native adapter owns COM message pumping inside poll().
            for event in adapter.poll() or []:
                engine.handle(event)
            if wait_until is not None and now < wait_until:
                time.sleep(min(POLL_INTERVAL, max(0, wait_until - now)))
                continue
            wait_until = None
            if script is not None:
                line = next(script, _EOF)
            else:
                try:
                    line = commands.get_nowait()
                except queue.Empty:
                    line = None
            if line is _EOF:
                break
            elif isinstance(line, _InputFailure):
                raise CommandError("cannot read console input: {}".format(line.message))
            elif line is not None:
                log("command", text=line.strip())
                try:
                    quit_requested, seconds = _dispatch(line, show, engine, adapter, mode == "simulate")
                except (CommandError, PlaybackError) as exc:
                    log("command rejected", error=str(exc))
                    print("ERROR: {}".format(exc), file=sys.stderr)
                    if not interactive:
                        outcome = 1
                        break
                else:
                    if quit_requested:
                        break
                    if seconds is not None:
                        wait_until = time.monotonic() + seconds
                if interactive:
                    print("multippt> ", end="", flush=True)
            time.sleep(POLL_INTERVAL)
    except KeyboardInterrupt:
        print("Interrupted; closing playback.", file=sys.stderr)
        outcome = 130
    finally:
        if adapter is not None:
            try:
                adapter.close()
            except Exception as exc:
                print("ERROR: playback cleanup failed: {}".format(exc), file=sys.stderr)
                if outcome == 0:
                    outcome = 2
        if log_file is not None:
            log_file.close()
    return outcome


def main(argv=None):
    args = build_parser().parse_args(argv)
    try:
        if args.command == "validate":
            show = _load_show(args.show)
            print("OK: YAML structure and references validated.")
            if show.get("runtime", {}).get("mode", "normal") != "simulate":
                print("Deck file existence checked only; PPTX contents were not inspected.")
            print("resource-not-verified: real slide/shape IDs, screens and software capabilities were not verified.")
            return 0
        if args.command == "screens":
            displays = _enumerate_displays()
            for display in displays:
                print("{}: {} bounds={} primary={}".format(
                    display.get("id"), display.get("label", ""), display.get("bounds"), display.get("primary", False)))
            if not displays:
                print("No displays found.")
            return 0
        if args.command == "inspect":
            deck = _inspect_deck(args.deck)
            print("PPTX: {}".format(deck.get("path", args.deck)))
            for slide in deck.get("slides", []):
                print("Slide {}: slideId={} name={}".format(slide.get("index"), slide.get("slideId"), slide.get("name", "")))
                for shape in slide.get("shapes", []):
                    print("  shapeId={} name={} type={} trigger={} text={}".format(
                        shape.get("shapeId"), shape.get("name", ""), shape.get("type", ""),
                        shape.get("isTrigger", False), str(shape.get("text", "")).replace("\n", " ")))
            print("Read from OOXML only; playback and trigger detection were not tested.")
            return 0
        return _run(args)
    except CommandError as exc:
        print("ERROR: {}".format(exc), file=sys.stderr)
        return 1
    except KeyboardInterrupt:
        print("Interrupted.", file=sys.stderr)
        return 130
    except (PlaybackError, OSError, ImportError, RuntimeError) as exc:
        print("RUNTIME ERROR: {}".format(exc), file=sys.stderr)
        return 2
