"""Opt-in Office check of inherited settings and mixed fullscreen/window layout.

Creates and saves temporary fixtures only, then opens them read-only through
MultiPPT. Existing user presentations are neither closed nor modified.
Run: python tools/verify_native_settings.py
"""

import copy
import hashlib
import shutil
import sys
import tempfile
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

from multippt import screens
from multippt.powerpoint import PowerPointAdapter


PROPERTIES = ("ShowType", "ShowPresenterView", "ShowScrollbar", "LoopUntilStopped",
              "AdvanceMode", "ShowWithAnimation", "ShowWithNarration", "RangeType",
              "StartingSlide", "EndingSlide")


def settings_values(settings):
    return {name: int(getattr(settings, name)) for name in PROPERTIES}


def bounds(adapter, session):
    windows = screens.powerpoint_windows(adapter._powerpoint_pid)
    return tuple(next(item["bounds"] for item in windows if item["hwnd"] == session.native_hwnd))


class ObservedAdapter(PowerPointAdapter):
    def _open_and_inspect(self):
        super()._open_and_inspect()
        self.original_settings = {
            name: settings_values(session.presentation.SlideShowSettings)
            for name, session in self._sessions.items()}
        self.original_bounds = {}

    def _bind_native_window(self, session, native_before):
        hwnd = super()._bind_native_window(session, native_before)
        item = next(item for item in screens.powerpoint_windows(self._powerpoint_pid)
                    if item["hwnd"] == hwnd)
        self.original_bounds[str(session.path)] = tuple(item["bounds"])
        return hwnd


def main():
    import pythoncom
    import win32com.client

    source = ROOT / "examples/04-live-demo/slides/a.pptx"
    original_hash = hashlib.sha256(source.read_bytes()).hexdigest()
    records = []
    results = []

    def passed(message):
        results.append(message)
        print("PASS " + message, flush=True)

    with tempfile.TemporaryDirectory(prefix="multippt-settings-") as directory:
        paths = {name: Path(directory) / (name + ".pptx") for name in ("full", "left", "right")}
        pythoncom.CoInitialize()
        app = None
        try:
            app = win32com.client.DispatchEx("PowerPoint.Application")
            for name, path in paths.items():
                shutil.copy2(source, path)
                presentation = app.Presentations.Open(str(path), 0, 0, 0)
                try:
                    settings = presentation.SlideShowSettings
                    settings.ShowType = 1 if name == "full" else 2
                    settings.ShowPresenterView = 0
                    settings.ShowScrollbar = -1
                    settings.LoopUntilStopped = 0
                    settings.AdvanceMode = 1
                    settings.ShowWithAnimation = -1
                    settings.ShowWithNarration = 0
                    settings.RangeType = 2
                    settings.StartingSlide = 2
                    settings.EndingSlide = 3
                    presentation.Save()
                finally:
                    presentation.Close()
                    presentation = None
        finally:
            app = None  # Never Quit a potentially shared Office instance.
            pythoncom.CoUninitialize()

        fixture_hashes = {name: hashlib.sha256(path.read_bytes()).hexdigest() for name, path in paths.items()}

        def show_for(names):
            return {"channels": {name: {"deck": str(paths[name]), "slides": {
                "ready": {"slideId": 256}, "linked": {"slideId": 257}, "back": {"slideId": 258}}}
                for name in names}, "rules": []}

        try:
            for name in ("full", "left"):
                adapter = ObservedAdapter(show_for([name]), {name: paths[name]}, log=records.append)
                try:
                    baseline = adapter.start()
                    session = adapter._sessions[name]
                    assert settings_values(session.presentation.SlideShowSettings) == adapter.original_settings[name]
                    assert bounds(adapter, session) == adapter.original_bounds[str(session.path)]
                    assert baseline[name] == "linked", baseline
                    assert bool(session.window.IsFullScreen) == (name == "full")
                    passed("{}: inherited native type/settings/slide range and unchanged native screen rectangle".format(name))
                finally:
                    adapter.close()

            show = show_for(paths)
            adapter = ObservedAdapter(show, paths, rehearsal=True, log=records.append)
            try:
                baseline = adapter.start()
                full = adapter._sessions["full"]
                assert bool(full.window.IsFullScreen)
                assert bounds(adapter, full) == adapter.original_bounds[str(full.path)]
                assert settings_values(full.presentation.SlideShowSettings) == adapter.original_settings["full"]
                left = bounds(adapter, adapter._sessions["left"])
                right = bounds(adapter, adapter._sessions["right"])
                assert left != right, (left, right)
                intersection = max(0, min(left[2], right[2]) - max(left[0], right[0])) * max(
                    0, min(left[3], right[3]) - max(left[1], right[1]))
                assert intersection == 0, (left, right)
                for name in ("left", "right"):
                    assert not bool(adapter._sessions[name].window.IsFullScreen)
                    assert settings_values(adapter._sessions[name].presentation.SlideShowSettings) == adapter.original_settings[name]
                assert all(page == "linked" for page in baseline.values()), baseline
                passed("mixed rehearsal: fullscreen untouched; only two native window shows tiled without overlap")
            finally:
                adapter.close()

            show = show_for(["full"])
            show["channels"]["full"]["playback"] = {
                "showType": "window2", "loop": True, "timings": True,
                "animations": False, "narration": True, "presenterView": False, "scrollbar": False}
            adapter = ObservedAdapter(show, {"full": paths["full"]}, rehearsal=True, log=records.append)
            try:
                adapter.start()
                session = adapter._sessions["full"]
                values = settings_values(session.presentation.SlideShowSettings)
                expected = dict(copy.deepcopy(adapter.original_settings["full"]), ShowType=4,
                                LoopUntilStopped=-1, AdvanceMode=2, ShowWithAnimation=0,
                                ShowWithNarration=-1, ShowPresenterView=0, ShowScrollbar=0)
                assert values == expected, (values, expected)
                assert not bool(session.window.IsFullScreen)
                passed("explicit YAML playback overrides applied; false values respected; untouched range retained")
            finally:
                adapter.close()

            assert fixture_hashes == {name: hashlib.sha256(path.read_bytes()).hexdigest() for name, path in paths.items()}
            passed("temporary source fixtures unchanged by playback")
        finally:
            destination = ROOT / "artifacts/native-settings.log"
            destination.parent.mkdir(exist_ok=True)
            destination.write_text("\n".join(results + [repr(record) for record in records]) + "\n", encoding="utf-8")
    assert hashlib.sha256(source.read_bytes()).hexdigest() == original_hash
    passed("original demo unchanged")


if __name__ == "__main__":
    main()
