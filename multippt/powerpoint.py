"""Owned, read-only PowerPoint sessions driven on one COM STA thread.

Native callbacks are diagnostics/wakeups, not page-change facts. Facts come from
the retained slideshow window. ``external`` means a change not attributable to
this adapter's command; it does not prove a human clicked a particular control.
"""

import os
import math
import threading
import time
from dataclasses import dataclass
from pathlib import Path

from . import screens
from .models import ActionResult, Event, PlaybackError


def _load_com():
    try:
        import pythoncom
        import win32com.client
        return pythoncom, win32com.client
    except ImportError as exc:
        raise PlaybackError("PowerPoint playback requires Windows and pywin32.") from exc


def _items(collection):
    for index in range(1, int(collection.Count) + 1):
        yield collection.Item(index)


def _path_key(path):
    return os.path.normcase(os.path.realpath(str(path)))


def _shape_map(shapes):
    result = {}
    for shape in _items(shapes):
        result[int(shape.Id)] = shape
        try:
            if int(shape.Type) == 6:  # msoGroup
                result.update(_shape_map(shape.GroupItems))
        except (AttributeError, TypeError, ValueError):
            pass
    return result


def _safe(getter):
    try:
        value = getter()
        return value if isinstance(value, (str, int, float, bool, type(None))) else str(value)
    except Exception as exc:
        return {"unavailable": str(exc)}


@dataclass
class _Session:
    presentation: object
    path: Path
    slide_indices: dict
    alias_by_id: dict
    window: object = None
    native_hwnd: object = None
    show_type: object = None
    full_screen: object = None
    baseline_id: object = None
    pending: bool = False
    uncertain: bool = False
    unavailable: bool = False
    no_current_slide: bool = False
    last_error: str = ""


class _PowerPointEvents:
    """Kept alive by the adapter for the complete COM session."""

    adapter = None

    def OnSlideShowNextSlide(self, window):
        if self.adapter:
            self.adapter._native_event("SlideShowNextSlide", window)

    def OnSlideShowNextBuild(self, window):
        if self.adapter:
            self.adapter._native_event("SlideShowNextBuild", window)

    def OnSlideShowNextClick(self, window, effect):
        if self.adapter:
            self.adapter._native_event("SlideShowNextClick", window, effect)

    def OnSlideShowOnNext(self, window):
        if self.adapter:
            self.adapter._native_event("SlideShowOnNext", window)

    def OnSlideShowOnPrevious(self, window):
        if self.adapter:
            self.adapter._native_event("SlideShowOnPrevious", window)

    def OnSlideShowEnd(self, presentation):
        if self.adapter:
            self.adapter._native_end(presentation)


class PowerPointAdapter:
    VERIFY_TIMEOUT = 2.0

    def __init__(self, show, paths, rehearsal=False, log=None):
        self.show = show
        self.paths = {channel: Path(path) for channel, path in paths.items()}
        self.rehearsal = rehearsal
        self.log = log
        self.inspection = {}
        self._sessions = {}
        self._app = None
        self._pythoncom = None
        self._client = None
        self._event_sink = None
        self._thread_id = None
        self._com_initialized = False
        self._started = False
        self._dirty = False
        self._positions = {}
        self._display_ids = {}
        self._display_layouts = {}
        self._tiled_channels = set()
        self._next_display_check = 0.0
        self._powerpoint_pid = None

    def _log(self, kind, **fields):
        if self.log is not None:
            try:
                self.log(dict(kind=kind, **fields))
            except Exception:
                # Logging must not repeat or interrupt an Office command.
                pass

    def _check_thread(self):
        if self._thread_id is not None and threading.get_ident() != self._thread_id:
            raise PlaybackError("Use PowerPointAdapter only from its owning COM STA thread.")

    def _validate_files_and_engines(self):
        seen = set()
        for channel, config in self.show["channels"].items():
            engine = config.get("engine", self.show.get("engine", "powerpoint"))
            if engine != "powerpoint":
                raise PlaybackError("Channel {!r}: WPS playback adapter is not implemented.".format(channel))
            path = self.paths.get(channel)
            if path is None or not path.is_file():
                raise PlaybackError("Channel {!r}: PPTX file does not exist: {}".format(channel, path))
            if path.suffix.lower() != ".pptx":
                raise PlaybackError("Channel {!r}: only local PPTX files are supported.".format(channel))
            key = _path_key(path)
            if key in seen:
                raise PlaybackError("Two channels cannot currently open the same PPTX path; use separate copies.")
            seen.add(key)

    def _connect(self):
        self._check_thread()
        self._thread_id = threading.get_ident()
        self._pythoncom, self._client = _load_com()
        self._pythoncom.CoInitializeEx(self._pythoncom.COINIT_APARTMENTTHREADED)
        self._com_initialized = True
        # PowerPoint may share an existing application despite DispatchEx. We
        # therefore never assume application ownership and never call Quit.
        self._app = self._client.DispatchEx("PowerPoint.Application")
        try:
            self._event_sink = self._client.WithEvents(self._app, _PowerPointEvents)
            self._event_sink.adapter = self
            self._log("native-event-subscription", available=True)
        except Exception as exc:
            self._event_sink = None
            self._log("native-event-subscription", available=False, error=str(exc),
                      message="Page polling remains available; native trigger diagnostics are unavailable.")

    def pump(self):
        self._check_thread()
        if self._pythoncom is not None:
            self._pythoncom.PumpWaitingMessages()

    def _existing_paths(self):
        return {_path_key(pres.FullName) for pres in _items(self._app.Presentations)}

    def _open_and_inspect(self):
        self.inspection = {
            "engine": "powerpoint", "version": _safe(lambda: self._app.Version),
            "nativeCallbacksAvailable": self._event_sink is not None,
            "capabilities": {
                "shapeTriggered": {
                    "supported": False,
                    "reason": "Native trigger provenance has not been validated. Static TriggerShape metadata is not an event guarantee.",
                }
            },
            "channels": {},
        }
        for channel, config in self.show["channels"].items():
            path = self.paths[channel].resolve()
            if _path_key(path) in self._existing_paths():
                raise PlaybackError(
                    "Channel {!r}: this presentation is already open; this adapter will not take over or close it.".format(channel))
            presentation = self._app.Presentations.Open(str(path), -1, 0, 0)
            # Only presentations returned from our own successful Open are owned.
            session = _Session(presentation, path, {}, {})
            self._sessions[channel] = session
            channel_info = {"path": str(path), "slides": {}}
            self.inspection["channels"][channel] = channel_info
            for alias, binding in config["slides"].items():
                try:
                    slide = presentation.Slides.FindBySlideID(binding["slideId"])
                    slide_id = int(slide.SlideID)
                    if slide_id != binding["slideId"]:
                        raise ValueError("returned a different SlideID")
                except Exception as exc:
                    raise PlaybackError("Channel {!r}: page {!r} SlideID {} does not exist.".format(
                        channel, alias, binding["slideId"])) from exc
                session.slide_indices[alias] = int(slide.SlideIndex)
                session.alias_by_id[slide_id] = alias
                shapes = _shape_map(slide.Shapes)
                for shape_alias, shape_binding in binding.get("shapes", {}).items():
                    if shape_binding["shapeId"] not in shapes:
                        raise PlaybackError("Channel {!r}: shape {!r} ID {} is absent on page {!r}.".format(
                            channel, shape_alias, shape_binding["shapeId"], alias))
                channel_info["slides"][alias] = {
                    "slideId": slide_id,
                    "slideIndex": int(slide.SlideIndex),
                    "name": _safe(lambda: slide.Name),
                    "shapeIds": sorted(shapes),
                    "interactiveSequences": self._inspect_triggers(slide),
                }
            self._log("presentation-preflight", channel=channel, details=channel_info)

    def _inspect_triggers(self, slide):
        result = []
        try:
            for sequence_index, sequence in enumerate(_items(slide.TimeLine.InteractiveSequences), 1):
                for effect_index, effect in enumerate(_items(sequence), 1):
                    result.append({
                        "sequence": sequence_index,
                        "effect": effect_index,
                        "animatedShapeId": _safe(lambda: int(effect.Shape.Id)),
                        "triggerShapeId": _safe(lambda: int(effect.Timing.TriggerShape.Id)),
                        "triggerType": _safe(lambda: int(effect.Timing.TriggerType)),
                    })
        except Exception as exc:
            result.append({"unavailable": str(exc)})
        return result

    def inspect(self):
        """Read bound pages/objects and trigger metadata without starting a show.

        Opens only our read-only presentations and closes them before returning.
        Does not claim live trigger capability or require configured screens.
        """
        if self._started or self._sessions:
            raise PlaybackError("Inspection requires a fresh, stopped adapter.")
        self._validate_files_and_engines()
        try:
            self._connect()
            self._open_and_inspect()
            self.inspection["displays"] = screens.enumerate_displays()
            return self.inspection
        finally:
            self.close()

    def start(self):
        if self._started or self._sessions:
            raise PlaybackError("This adapter is already running.")
        self._validate_files_and_engines()
        display_list = screens.enumerate_displays()
        bindings = screens.resolve_display_bindings(self.show["channels"], display_list)
        if self.rehearsal:
            self._log("rehearsal", message="Only window/window2 shows are tiled, grouped by their explicit or native display; speaker/kiosk types are preserved.")
        try:
            self._connect()
            self._open_and_inspect()
            blocked = [index + 1 for index, rule in enumerate(self.show.get("rules", []))
                       if rule.get("enabled", True) and rule["when"]["type"] == "shapeTriggered"]
            if blocked:
                raise PlaybackError(
                    "Enabled shapeTriggered rules {} are blocked: reliable original-object trigger capture "
                    "has not been validated. inspect() provides static trigger metadata; disabling a rule "
                    "only permits diagnostics and does not satisfy the original-trigger requirement.".format(blocked))
            for channel, session in self._sessions.items():
                settings = session.presentation.SlideShowSettings
                self._apply_playback_settings(channel, settings)
                native_before = screens.powerpoint_windows(self._powerpoint_pid)
                session.window = settings.Run()
                if session.window is None:
                    raise PlaybackError("Channel {!r}: PowerPoint returned no slideshow window.".format(channel))
                view = session.window.View
                if not callable(view.GotoSlide):
                    raise PlaybackError("Channel {!r}: GotoSlide is unavailable.".format(channel))
                if any(action["type"] == "gotoClick" and action["channel"] == channel
                       for rule in self.show.get("rules", []) if rule.get("enabled", True)
                       for action in rule["actions"]):
                    if not callable(view.Next) or not callable(view.GetClickIndex) or not callable(view.GetClickCount):
                        raise PlaybackError("Channel {!r}: limited-next-click control is unavailable.".format(channel))
                session.native_hwnd = self._bind_native_window(session, native_before)
                session.show_type = int(settings.ShowType)
                if session.show_type not in (1, 2, 3, 4):
                    raise PlaybackError("Channel {!r}: unsupported native show type {}.".format(channel, session.show_type))
                session.full_screen = bool(session.window.IsFullScreen)
                self._log("native-show-mode", channel=channel, showType=session.show_type,
                          isFullScreen=session.full_screen)
                session.baseline_id = self._sample_slide_id(channel, session)
            self._apply_initial_placements(display_list, bindings)
            self._next_display_check = time.monotonic() + 1.0
            baseline = {}
            # Launching later windows can take long enough for an earlier deck's
            # native timings to advance. Arm only after sampling all final pages.
            for channel, session in self._sessions.items():
                session.baseline_id = self._sample_slide_id(channel, session)
                baseline[channel] = session.alias_by_id.get(session.baseline_id)
            self._started = True
            self._log("playback-started", baseline=baseline, rehearsal=self.rehearsal,
                      message="external page changes mean non-adapter changes; they do not identify human input. Initial pages are baseline only.")
            return baseline
        except Exception as exc:
            self.close()
            if isinstance(exc, PlaybackError):
                raise
            raise PlaybackError("PowerPoint startup failed: {}".format(exc)) from exc

    def _apply_playback_settings(self, channel, settings):
        """Apply only user-provided overrides; absent values stay native."""
        overrides = self.show["channels"][channel].get("playback", {})
        show_types = {"speaker": 1, "window": 2, "kiosk": 3, "window2": 4}
        if "showType" in overrides:
            if overrides["showType"] not in show_types:
                raise PlaybackError("Channel {!r}: unsupported playback.showType.".format(channel))
            settings.ShowType = show_types[overrides["showType"]]
        properties = {
            "loop": "LoopUntilStopped", "timings": "AdvanceMode",
            "animations": "ShowWithAnimation", "narration": "ShowWithNarration",
            "presenterView": "ShowPresenterView", "scrollbar": "ShowScrollbar",
        }
        for key, property_name in properties.items():
            if key not in overrides:
                continue
            value = overrides[key]
            if type(value) is not bool:
                raise PlaybackError("Channel {!r}: playback.{} must be boolean.".format(channel, key))
            native_value = (2 if value else 1) if key == "timings" else (-1 if value else 0)
            setattr(settings, property_name, native_value)
        self._log("playback-settings", channel=channel, overrides=dict(overrides),
                  message="Omitted playback settings and the native presentation screen are inherited.")

    def _native_bounds(self, session):
        window = next((item for item in screens.powerpoint_windows(self._powerpoint_pid)
                       if item["hwnd"] == session.native_hwnd), None)
        if window is None:
            raise PlaybackError("The bound PowerPoint slideshow window has closed.")
        return tuple(window["bounds"])

    @staticmethod
    def _display_layout(display):
        return (tuple(display["bounds"]), tuple(display.get("workArea", display["bounds"])))

    def _place_verified(self, channel, bounds):
        session = self._sessions[channel]
        bounds = tuple(bounds)
        if self._native_bounds(session) != bounds:
            screens.position_window(session.native_hwnd, bounds, borderless=False)
        def matches():
            actual = self._native_bounds(session)
            return (len(actual) == 4 and all(abs(a - b) <= 2 for a, b in zip(actual, bounds))
                    and int(session.presentation.SlideShowSettings.ShowType) == session.show_type
                    and (session.show_type not in (1, 3) or bool(session.window.IsFullScreen)))
        if not self._wait_for(matches):
            raise PlaybackError("Channel {!r}: PowerPoint did not retain the requested screen placement and show type.".format(channel))
        self._positions[channel] = bounds
        self._log("window-positioned", channel=channel, bounds=bounds, showType=session.show_type,
                  message="Explicit display/rehearsal placement observed; native window styling is preserved.")

    def _apply_initial_placements(self, displays, bindings):
        groups = {}
        for channel, session in self._sessions.items():
            display = bindings.get(channel)
            if self.rehearsal and session.show_type in (2, 4) and not session.full_screen:
                if display is None:
                    display = screens.display_for_bounds(self._native_bounds(session), displays)
                groups.setdefault(display["id"], []).append(channel)
                self._tiled_channels.add(channel)
            elif display is not None:
                # Speaker/kiosk keep their native show type and fill only an
                # explicitly selected screen. Normal windows retain their size.
                bounds = (tuple(display["bounds"]) if session.show_type in (1, 3)
                          else screens.move_bounds_to_display(self._native_bounds(session), display))
                self._place_verified(channel, bounds)
            if display is not None:
                self._display_ids[channel] = display["id"]
                self._display_layouts[channel] = self._display_layout(display)
        for channel, bounds in screens.tiled_placements(groups, displays).items():
            self._place_verified(channel, bounds)

    def _read_slide_id(self, session):
        return int(session.window.View.Slide.SlideID)

    @staticmethod
    def _is_no_current_slide(error):
        # 0x80048240 alone means "invalid request", not specifically no page.
        # Require the actual Slide getter diagnostic as well as that HRESULT.
        info = getattr(error, "excepinfo", None)
        if not info:
            args = getattr(error, "args", ())
            info = args[2] if len(args) > 2 else None
        if not isinstance(info, (tuple, list)) or len(info) < 6:
            return False
        description = " ".join(str(info[2]).lower().split())
        return (info[5] in (-2147188160, 0x80048240)
                and "slideshowview.slide" in description
                and "no slide is currently in view" in description)

    def _live_view_state(self, session):
        """Validate the retained show object and its previously bound native window.

        State=Done is still a controllable show on tested PowerPoint builds.
        An editor frame alone, or a different document reusing its HWND, is not.
        """
        if _path_key(session.window.Presentation.FullName) != _path_key(session.path):
            raise PlaybackError("The retained slideshow no longer belongs to this channel.")
        if not any(self._same_show_window(candidate, session.window)
                   for candidate in _items(self._app.SlideShowWindows)):
            raise PlaybackError("The original slideshow is no longer in PowerPoint's live show collection.")
        state = int(session.window.View.State)
        if state not in (1, 2, 3, 4, 5):
            raise PlaybackError("The retained slideshow has an invalid state.")
        if not any(item["hwnd"] == session.native_hwnd
                   for item in screens.powerpoint_windows(self._powerpoint_pid)):
            raise PlaybackError("The bound PowerPoint slideshow window has closed.")
        return state

    def _same_show_window(self, candidate, retained):
        if candidate is retained:
            return True
        # COM can hand out a fresh Python wrapper for the same show. IUnknown
        # identity rejects a different show reusing its path or native HWND.
        try:
            iid = self._pythoncom.IID_IUnknown
            return candidate._oleobj_.QueryInterface(iid) == retained._oleobj_.QueryInterface(iid)
        except Exception:
            return False

    def _sample_slide_id(self, channel, session):
        """Read a page, retaining a live no-page show without inventing events."""
        try:
            slide_id = self._read_slide_id(session)
        except Exception as exc:
            if self._is_no_current_slide(exc):
                try:
                    state = self._live_view_state(session)
                except Exception as live_error:
                    self._pause_unavailable(channel, session, live_error)
                    raise
                if not session.no_current_slide:
                    self._log("page-unavailable", channel=channel, viewState=state,
                              reason="end-of-show" if state == 5 else "no-current-slide",
                              message="Owned show remains connected; gotoSlide can restore a page.")
                session.no_current_slide = True
                if not session.uncertain:
                    session.last_error = str(exc)
                return None
            self._pause_unavailable(channel, session, exc)
            raise
        if session.no_current_slide:
            try:
                self._live_view_state(session)
            except Exception as exc:
                self._pause_unavailable(channel, session, exc)
                raise
            # There is no reliable history during the gap. Rebaseline silently;
            # only a verified command can emit an attributed recovery event.
            session.no_current_slide = False
            session.baseline_id = slide_id
            if not session.uncertain:
                session.last_error = ""
            self._log("page-readable", channel=channel, slideId=slide_id,
                      uncertain=session.uncertain,
                      message=("Page readable, but command result remains unknown; channel stays paused."
                               if session.uncertain else
                               "Baseline restored; no missed page events are replayed."))
        return slide_id

    def _bind_native_window(self, session, native_before):
        """Bind only an explicit COM HWND or a unique newly created show window."""
        previous = {item["hwnd"] for item in native_before}
        owned = {item.native_hwnd for item in self._sessions.values() if item.native_hwnd is not None}
        try:
            direct = int(session.window.HWND)
            if direct < 0:
                direct &= 0xFFFFFFFF
        except Exception:
            direct = None
        deadline = time.monotonic() + self.VERIFY_TIMEOUT
        fresh_window_grace = time.monotonic() + min(self.VERIFY_TIMEOUT, 0.25)
        while True:
            self.pump()
            windows = screens.powerpoint_windows(self._powerpoint_pid)
            candidate = None
            if direct is not None:
                candidate = next((item for item in windows if item["hwnd"] == direct and direct not in owned), None)
            if candidate is None:
                fresh = [item for item in windows if item["hwnd"] not in previous and item["hwnd"] not in owned]
                show_windows = [item for item in fresh if item["class"].lower() == "screenclass"]
                candidates = show_windows or fresh
                if len(candidates) == 1:
                    candidate = candidates[0]
                elif len(candidates) > 1:
                    raise PlaybackError("Multiple new PowerPoint windows appeared; refusing ambiguous screen placement.")
            if candidate is not None:
                self._powerpoint_pid = candidate["pid"]
                self._log("native-window-bound", hwnd=candidate["hwnd"], pid=candidate["pid"],
                          windowClass=candidate["class"], method="COM-HWND" if direct == candidate["hwnd"] else "unique-Run-window-difference")
                return candidate["hwnd"]
            if windows and time.monotonic() >= fresh_window_grace:
                candidate = self._geometry_window_challenge(session, windows)
                if candidate["hwnd"] in owned:
                    raise PlaybackError("PowerPoint reused a native window already assigned to another channel; independent placement is unavailable.")
                self._powerpoint_pid = candidate["pid"]
                self._log("native-window-bound", hwnd=candidate["hwnd"], pid=candidate["pid"],
                          windowClass=candidate["class"], method="COM-geometry-challenge")
                return candidate["hwnd"]
            if time.monotonic() >= deadline:
                raise PlaybackError("Cannot uniquely identify this PowerPoint slideshow's native window; no title-based fallback is used.")
            time.sleep(0.02)

    def _geometry_window_challenge(self, session, before):
        """Identify a reused frame by reversible geometry changes on our COM object.

        A native window must uniquely move and return to its original rectangle.
        A title match, or a frame merely belonging to PowerPoint, is insufficient.
        """
        originals = {item["hwnd"]: item for item in before if "bounds" in item}
        if not originals:
            raise PlaybackError("No native window rectangles are available for an ownership challenge.")
        window = session.window
        try:
            old_left, old_top = float(window.Left), float(window.Top)
            if not math.isfinite(old_left) or not math.isfinite(old_top):
                raise ValueError("non-finite window position")
            old_size = None
            try:
                old_size = (float(window.Width), float(window.Height))
            except Exception:
                pass
        except Exception as exc:
            raise PlaybackError("This COM slideshow exposes neither HWND nor usable window geometry.") from exc
        moved = {}
        challenge_error = None
        restore_error = None
        try:
            window.Left = old_left + 17.0
            window.Top = old_top + 13.0
            end = time.monotonic() + min(self.VERIFY_TIMEOUT, 0.5)
            while True:
                self.pump()
                for item in screens.powerpoint_windows(self._powerpoint_pid):
                    initial = originals.get(item["hwnd"])
                    if initial and item["pid"] == initial["pid"] and tuple(item.get("bounds", ())) != tuple(initial["bounds"]):
                        moved[item["hwnd"]] = item
                if moved or time.monotonic() >= end:
                    break
                time.sleep(0.02)
            # A second observation rejects multiple windows moved by one setter.
            time.sleep(0.03)
            self.pump()
            for item in screens.powerpoint_windows(self._powerpoint_pid):
                initial = originals.get(item["hwnd"])
                if initial and item["pid"] == initial["pid"] and tuple(item.get("bounds", ())) != tuple(initial["bounds"]):
                    moved[item["hwnd"]] = item
        except Exception as exc:
            challenge_error = exc
        finally:
            try:
                window.Left = old_left
                window.Top = old_top
                if old_size is not None:
                    window.Width, window.Height = old_size
                self.pump()
            except Exception as exc:
                restore_error = exc
        if challenge_error is not None or restore_error is not None:
            raise PlaybackError("Could not safely complete the COM window ownership challenge: {}".format(
                restore_error or challenge_error))
        if len(moved) != 1:
            raise PlaybackError("COM geometry challenge moved {} native windows; unique ownership is not established.".format(len(moved)))
        hwnd, candidate = next(iter(moved.items()))
        original = originals[hwnd]

        def restored():
            item = next((entry for entry in screens.powerpoint_windows(self._powerpoint_pid)
                         if entry["hwnd"] == hwnd and entry["pid"] == original["pid"]), None)
            return bool(item and len(item.get("bounds", ())) == 4
                        and all(abs(a - b) <= 2 for a, b in zip(item["bounds"], original["bounds"])))

        if not self._wait_for(restored):
            raise PlaybackError("COM geometry challenge did not restore the native window; refusing ambiguous placement.")
        return candidate

    def _session(self, channel):
        self._check_thread()
        if not self._started or channel not in self._sessions:
            raise PlaybackError("The requested channel is not running.")
        session = self._sessions[channel]
        if session.unavailable or session.uncertain:
            raise PlaybackError("Channel {!r} is paused after an unavailable or uncertain native result; stop and restart to re-establish its baseline.".format(channel))
        return session

    def snapshot(self):
        self._check_thread()
        pages = {}
        for channel, session in self._sessions.items():
            if session.window is None or session.uncertain or session.unavailable:
                pages[channel] = None
                continue
            try:
                pages[channel] = session.alias_by_id.get(self._sample_slide_id(channel, session))
            except Exception:
                pages[channel] = None
        return pages

    def health(self):
        """Return the latest observed connection state, independent of page aliases."""
        self._check_thread()
        return {
            channel: bool(self._started and channel in self._sessions
                          and self._sessions[channel].window is not None
                          and not self._sessions[channel].unavailable
                          and not self._sessions[channel].uncertain)
            for channel in self.show["channels"]
        }

    def _pause_unavailable(self, channel, session, error):
        if session.unavailable:
            return
        session.unavailable = True
        session.last_error = str(error)
        self._log("channel-paused", channel=channel, reason="native-window-unavailable", error=str(error))

    def _wait_for(self, predicate):
        end = time.monotonic() + self.VERIFY_TIMEOUT
        while True:
            self.pump()
            if predicate():
                return True
            if time.monotonic() >= end:
                return False
            time.sleep(0.02)

    def execute(self, action, chain_id):
        return self._execute(action, chain_id, "linked")

    def _execute(self, action, chain_id, origin):
        self._check_thread()
        channel = action.get("channel")
        try:
            session = self._session(channel)
            alias = action["slide"]
            if alias not in session.slide_indices:
                raise PlaybackError("Unknown target page {!r}.".format(alias))
            expected = next(slide_id for slide_id, name in session.alias_by_id.items() if name == alias)
            before = self._sample_slide_id(channel, session)
            view = session.window.View
            kind = action["type"]
            if kind == "gotoClick":
                if before != expected:
                    raise PlaybackError("gotoClick requires the target to already be on page {!r}; add gotoSlide first.".format(alias))
                index = action["clickIndex"]
                if type(index) is not int or not 1 <= index <= int(view.GetClickCount()):
                    raise PlaybackError("Click index {!r} is outside this page's native click count.".format(index))
                current_index = int(view.GetClickIndex())
                if index != current_index + 1:
                    raise PlaybackError(
                        "PowerPoint limited-next-click supports only the next click (current {}, requested {}); "
                        "replay, skipping and backward requests are unavailable.".format(current_index, index))
            elif kind != "gotoSlide":
                raise PlaybackError("Unsupported PowerPoint action {!r}.".format(kind))
        except Exception as exc:
            return ActionResult("failed", str(exc))
        session.pending = True
        attempted = False
        try:
            if kind == "gotoSlide":
                attempted = True
                view.GotoSlide(session.slide_indices[alias], -1 if action.get("resetAnimations", True) else 0)
                verified = self._wait_for(lambda: self._sample_slide_id(channel, session) == expected)
            else:
                attempted = True
                # GotoClick can update its numeric state without displaying the
                # effect on tested Office builds. Only one native Next is used;
                # preconditions prohibit skipping, replay and advancing a page.
                view.Next()
                verified = self._wait_for(lambda: self._sample_slide_id(channel, session) == expected and int(view.GetClickIndex()) == index)
            if not verified:
                raise PlaybackError("Command returned, but the requested native state was not observed before timeout.")
            session.baseline_id = expected
            events = []
            if kind == "gotoSlide" and before != expected:
                events.append(Event("slideEntered", channel, alias, origin=origin, chain_id=chain_id))
            self._log("command-observed", channel=channel, action=kind, slide=alias, origin=origin,
                      chain_id=chain_id, control="limited-next-click" if kind == "gotoClick" else "goto-slide",
                      message="Native state observed; this is not an animation-completion or frame-render guarantee.")
            message = ("limited-next-click: native click state observed; animation completion/rendering is not verified."
                       if kind == "gotoClick" else "Native page state observed.")
            return ActionResult("observed", message, events)
        except Exception as exc:
            if attempted:
                session.uncertain = True
                session.last_error = str(exc)
                self._log("channel-paused", channel=channel, reason="command-result-unknown", error=str(exc))
                return ActionResult("unknown", str(exc))
            return ActionResult("failed", str(exc))
        finally:
            session.pending = False

    def navigate(self, channel, slide):
        """An explicit CLI user request; successful navigation is an external event."""
        result = self._execute({"type": "gotoSlide", "channel": channel, "slide": slide,
                                "resetAnimations": True}, None, "external")
        if result.status != "observed":
            raise PlaybackError(result.message)
        return result.events

    def poll(self):
        self._check_thread()
        if not self._started:
            return []
        self.pump()
        self._check_displays()
        events = []
        for channel, session in self._sessions.items():
            if session.unavailable or session.window is None:
                continue
            try:
                slide_id = self._sample_slide_id(channel, session)
            except Exception:
                continue
            if slide_id is None:
                continue
            if slide_id == session.baseline_id:
                continue
            session.baseline_id = slide_id
            origin = "unknown" if session.pending or session.uncertain else "external"
            alias = session.alias_by_id.get(slide_id)
            self._log("page-observed", channel=channel, slideId=slide_id, slide=alias, origin=origin)
            if alias is not None:
                events.append(Event("slideEntered", channel, alias, origin=origin))
        self._dirty = False
        return events

    def _check_displays(self):
        if not self._display_ids or time.monotonic() < self._next_display_check:
            return
        self._next_display_check = time.monotonic() + 1.0
        try:
            displays = screens.enumerate_displays()
            available = {display["id"]: display for display in displays}
        except Exception as exc:
            for channel in self._display_ids:
                session = self._sessions[channel]
                if not session.unavailable:
                    self._pause_unavailable(channel, session, "Cannot verify displays: {}".format(exc))
            return
        groups = {}
        changed = set()
        for channel, identifier in self._display_ids.items():
            session = self._sessions[channel]
            if session.unavailable:
                continue
            if identifier not in available:
                self._pause_unavailable(channel, session, "Bound display disconnected: {}".format(identifier))
                continue
            if channel in self._tiled_channels:
                groups.setdefault(identifier, []).append(channel)
            if self._display_layout(available[identifier]) != self._display_layouts[channel]:
                changed.add(channel)
        if not changed:
            return
        # Reflow a changed rehearsal display as a group, preserving native
        # speaker/kiosk shows and leaving inherited normal placements untouched.
        changed_groups = {identifier: channels for identifier, channels in groups.items()
                          if any(channel in changed for channel in channels)}
        try:
            tiled = screens.tiled_placements(changed_groups, displays)
        except Exception as exc:
            for channels in changed_groups.values():
                for channel in channels:
                    self._pause_unavailable(channel, self._sessions[channel], exc)
            tiled = {}
        for channel in changed | set(tiled):
            session = self._sessions[channel]
            if session.unavailable or session.uncertain:
                continue
            display = available[self._display_ids[channel]]
            try:
                if channel in self._tiled_channels:
                    if channel not in tiled:
                        continue
                    bounds = tiled[channel]
                elif session.show_type in (1, 3):
                    bounds = tuple(display["bounds"])
                else:
                    bounds = screens.move_bounds_to_display(self._native_bounds(session), display)
                self._place_verified(channel, bounds)
                self._display_layouts[channel] = self._display_layout(display)
                self._log("display-layout-changed", channel=channel, bounds=bounds)
            except Exception as exc:
                self._pause_unavailable(channel, session, exc)

    def _channel_for_presentation(self, presentation):
        try:
            key = _path_key(presentation.FullName)
            return next((name for name, session in self._sessions.items() if _path_key(session.path) == key), None)
        except Exception:
            return None

    def _native_end(self, presentation):
        channel = self._channel_for_presentation(presentation)
        if channel is not None:
            self._log("native-callback", event="SlideShowEnd", channel=channel)

    def _native_event(self, event, window, effect=None):
        """Raw diagnostics only. Never turn NextClick into shapeTriggered here."""
        self._dirty = True
        try:
            channel = self._channel_for_presentation(window.Presentation)
        except Exception:
            channel = None
        if channel is None:
            return  # Ignore callbacks for the user's unrelated presentations.
        hwnd = self._sessions[channel].native_hwnd
        details = {
            "event": event, "channel": channel, "hwnd": hwnd,
            "slideId": _safe(lambda: int(window.View.Slide.SlideID)),
            "clickIndex": _safe(lambda: int(window.View.GetClickIndex())),
        }
        if effect is not None:
            details.update({
                "animatedShapeId": _safe(lambda: int(effect.Shape.Id)),
                "triggerShapeId": _safe(lambda: int(effect.Timing.TriggerShape.Id)),
                "triggerType": _safe(lambda: int(effect.Timing.TriggerType)),
                "effectType": _safe(lambda: int(effect.EffectType)),
                "note": "Raw metadata only; not proof that a particular original trigger fired.",
            })
        self._log("native-callback", **details)

    def close(self):
        self._check_thread()
        self._started = False
        if self._event_sink is not None:
            try:
                self._event_sink.adapter = None
                self._event_sink.close()
            except Exception:
                pass
            self._event_sink = None
        for channel, session in list(self._sessions.items())[::-1]:
            if session.window is not None:
                try:
                    session.window.View.Exit()
                except Exception as exc:
                    self._log("cleanup-warning", channel=channel, action="exit-owned-show", error=str(exc))
            # A hidden read-only presentation can disappear when its show exits.
            try:
                if _path_key(session.path) not in self._existing_paths():
                    continue
            except Exception:
                pass
            try:
                # Discard only our in-memory slideshow settings, never save a file.
                session.presentation.Saved = -1
            except Exception as exc:
                if self._already_closed(exc):
                    continue
                self._log("cleanup-warning", channel=channel, action="discard-owned-settings", error=str(exc))
            try:
                session.presentation.Close()
            except Exception as exc:
                if not self._already_closed(exc):
                    self._log("cleanup-warning", channel=channel, action="close-owned-presentation", error=str(exc))
        self._sessions.clear()
        self._positions.clear()
        self._display_ids.clear()
        self._display_layouts.clear()
        self._tiled_channels.clear()
        self._powerpoint_pid = None
        self._app = None  # Do not Quit a potentially shared PowerPoint process.
        if self._com_initialized and self._pythoncom is not None:
            self._pythoncom.CoUninitialize()
        self._com_initialized = False
        self._pythoncom = None
        self._client = None
        self._thread_id = None

    @staticmethod
    def _already_closed(exc):
        compact = str(exc).lower().replace(" ", "")
        return ("objectdoesnotexist" in compact or "对象不存在" in compact
                or getattr(exc, "hresult", None) in (-2147417848, -2147023174, -2147220995))
