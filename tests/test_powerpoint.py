"""Behavioral adapter tests using COM doubles; never launch PowerPoint."""

import copy
import tempfile
import threading
import unittest
from contextlib import contextmanager
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import Mock, patch

from multippt import powerpoint, screens
from multippt.engine import Engine
from multippt.models import PlaybackError


class Collection:
    def __init__(self, items):
        self.items = list(items)

    @property
    def Count(self):
        return len(self.items)

    def Item(self, index):
        return self.items[index - 1]

    def FindBySlideID(self, slide_id):
        for item in self.items:
            if item.SlideID == slide_id:
                return item
        raise RuntimeError("missing SlideID")


class NoSlideError(Exception):
    """The COM exception observed at a live slideshow's end/transition gap."""

    def __init__(self, description="SlideShowView.Slide : No slide is currently in view."):
        self.hresult = -2147352567
        self.strerror = "Exception occurred."
        self.excepinfo = (0, "Microsoft PowerPoint", description, "", 0, -2147188160)
        self.argerror = None
        super().__init__(self.hresult, self.strerror, self.excepinfo, self.argerror)


class View:
    def __init__(self, slides):
        self.slides = slides
        self.slide = slides.Item(1)
        self.click = 0
        self.goto_calls = []
        self.click_calls = []
        self.next_calls = 0
        self.fail_after_move = False
        self.closed = False
        self.no_slide = False
        self.state = 1
        self.slide_error = None
        self.no_slide_reads = 0
        self.read_gaps_after_move = 0
        self.read_gaps_after_next = 0
        self.keep_no_slide_after_move = False

    @property
    def Slide(self):
        if self.closed:
            raise RuntimeError("window is closed")
        if self.slide_error is not None:
            raise self.slide_error
        if self.no_slide or self.no_slide_reads > 0:
            if self.no_slide_reads > 0:
                self.no_slide_reads -= 1
            raise NoSlideError()
        return self.slide

    @property
    def State(self):
        if self.closed:
            raise RuntimeError("window is closed")
        return self.state

    @property
    def CurrentShowPosition(self):
        if self.closed:
            raise RuntimeError("window is closed")
        return self.slides.Count + 1 if self.no_slide and self.state == 5 else self.slide.SlideIndex

    def GotoSlide(self, index, reset):
        self.goto_calls.append((index, reset))
        self.slide = self.slides.Item(index)
        self.no_slide = self.keep_no_slide_after_move
        self.state = 1
        self.no_slide_reads = self.read_gaps_after_move
        if reset:
            self.click = 0
        if self.fail_after_move:
            raise RuntimeError("RPC result lost after movement")

    def GotoClick(self, index):
        self.click_calls.append(index)
        self.click = index

    def Next(self):
        self.next_calls += 1
        if self.click < self.GetClickCount():
            self.click += 1
        elif self.slide.SlideIndex == self.slides.Count:
            self.no_slide = True
            self.state = 5
        else:
            self.slide = self.slides.Item(self.slide.SlideIndex + 1)
            self.click = 0
        self.no_slide_reads = self.read_gaps_after_next

    def GetClickIndex(self):
        return self.click

    def GetClickCount(self):
        return 2

    def Exit(self):
        self.closed = True


class Window:
    def __init__(self, hwnd, view, presentation):
        self.HWND, self.View, self.Presentation = hwnd, view, presentation
        self.Left, self.Top, self.Width, self.Height = 0.0, 0.0, 800.0, 600.0

    @property
    def bounds(self):
        return (int(self.Left), int(self.Top), int(self.Left + self.Width), int(self.Top + self.Height))

    @property
    def IsFullScreen(self):
        return getattr(self, "full_screen_override",
                       -1 if self.Presentation.SlideShowSettings.ShowType in (1, 3) else 0)


class ShowSettings(SimpleNamespace):
    def __init__(self, run):
        super().__init__(ShowType=4, LoopUntilStopped=0, AdvanceMode=2,
                         ShowWithAnimation=-1, ShowWithNarration=-1,
                         ShowPresenterView=-1, ShowScrollbar=-1, Run=run)
        self.writes = []

    def __setattr__(self, key, value):
        if "writes" in self.__dict__ and key != "writes":
            self.writes.append((key, value))
        super().__setattr__(key, value)


class Presentation:
    next_hwnd = 100

    def __init__(self, path):
        self.FullName = str(path)
        self.Name = Path(path).name
        self.closed = False
        self.native_visible = True
        self.in_slideshow_collection = True
        self.collection_window = None
        self.Saved = 0
        trigger = SimpleNamespace(Id=3, Type=1)
        effect = SimpleNamespace(Shape=SimpleNamespace(Id=9),
                                 Timing=SimpleNamespace(TriggerShape=trigger, TriggerType=4),
                                 EffectType=1)
        self.Slides = Collection([
            SimpleNamespace(SlideID=256, SlideIndex=1, Name="Opening",
                            Shapes=Collection([trigger]),
                            TimeLine=SimpleNamespace(InteractiveSequences=Collection([Collection([effect])]))),
            SimpleNamespace(SlideID=257, SlideIndex=2, Name="Details",
                            Shapes=Collection([]),
                            TimeLine=SimpleNamespace(InteractiveSequences=Collection([]))),
            SimpleNamespace(SlideID=258, SlideIndex=3, Name="Unbound",
                            Shapes=Collection([]),
                            TimeLine=SimpleNamespace(InteractiveSequences=Collection([]))),
        ])
        Presentation.next_hwnd += 1
        self.window = Window(Presentation.next_hwnd, View(self.Slides), self)
        self.started = False
        def run():
            self.started = True
            return self.window
        self.SlideShowSettings = ShowSettings(Mock(side_effect=run))

    def Close(self):
        self.closed = True


class Presentations(Collection):
    def __init__(self, initial=()):
        super().__init__(initial)
        self.open_calls = []

    def Open(self, path, readonly, untitled, with_window):
        self.open_calls.append((path, readonly, untitled, with_window))
        presentation = Presentation(path)
        self.items.append(presentation)
        return presentation


class Application(SimpleNamespace):
    @property
    def SlideShowWindows(self):
        windows = []
        for presentation in self.Presentations.items:
            window = presentation.collection_window or presentation.window
            if (presentation.started and not presentation.closed and not window.View.closed
                    and presentation.in_slideshow_collection):
                windows.append(window)
        return Collection(windows)


DISPLAYS = [
    {"id": "D1", "label": "One", "bounds": (0, 0, 1200, 800), "workArea": (0, 0, 1200, 760), "primary": True},
    {"id": "D2", "label": "Two", "bounds": (-1200, 0, 0, 800), "primary": False},
]


@contextmanager
def environment(initial=()):
    with tempfile.TemporaryDirectory() as directory:
        paths = {channel: Path(directory) / (channel + ".pptx") for channel in ("A", "B")}
        for path in paths.values():
            path.touch()  # Native parsing is deliberately replaced by the COM double.
        show = {
            "channels": {
                channel: {"deck": path.name, "displayId": "D" + str(index + 1),
                          "slides": {"intro": {"slideId": 256}, "details": {"slideId": 257}}}
                for index, (channel, path) in enumerate(paths.items())
            },
            "rules": [],
        }
        app = Application(Presentations=Presentations(initial), Version="mock", Quit=Mock())
        com = SimpleNamespace(COINIT_APARTMENTTHREADED=2, CoInitializeEx=Mock(),
                              CoUninitialize=Mock(), PumpWaitingMessages=Mock())
        client = SimpleNamespace(DispatchEx=Mock(return_value=app),
                                 WithEvents=Mock(side_effect=lambda _app, handler: handler()))
        def native_windows(pid=None):
            return [{"hwnd": presentation.native_hwnd, "pid": 1234, "class": "screenClass", "bounds": presentation.window.bounds}
                    for presentation in app.Presentations.items
                    if presentation.started and not presentation.closed and not presentation.window.View.closed
                    and presentation.native_visible]
        # Keep native HWND separate so tests can remove the unavailable COM member.
        original_open = app.Presentations.Open
        def open_presentation(*args):
            presentation = original_open(*args)
            presentation.native_hwnd = presentation.window.HWND
            return presentation
        app.Presentations.Open = open_presentation
        for presentation in initial:
            presentation.native_hwnd = presentation.window.HWND
        def place_window(hwnd, bounds, borderless=False):
            presentation = next(item for item in app.Presentations.items if item.native_hwnd == hwnd)
            window = presentation.window
            window.Left, window.Top = bounds[:2]
            window.Width, window.Height = bounds[2] - bounds[0], bounds[3] - bounds[1]
        with patch.object(powerpoint, "_load_com", return_value=(com, client)), \
             patch.object(screens, "enumerate_displays", return_value=copy.deepcopy(DISPLAYS)) as monitor_list, \
             patch.object(screens, "powerpoint_windows", side_effect=native_windows), \
             patch.object(screens, "position_window", side_effect=place_window) as position, \
             patch.object(screens, "foreground_window", return_value=55), \
             patch.object(screens, "restore_foreground", return_value=True):
            yield SimpleNamespace(show=show, paths=paths, app=app, com=com, client=client,
                                  monitors=monitor_list, position=position)


class PowerPointAdapterTests(unittest.TestCase):
    def test_start_owns_only_its_readonly_presentations_and_initial_pages_are_baseline(self):
        user = Presentation("C:/user/existing.pptx")
        with environment([user]) as env:
            adapter = powerpoint.PowerPointAdapter(env.show, env.paths)
            self.assertEqual(adapter.start(), {"A": "intro", "B": "intro"})
            self.assertEqual(adapter.poll(), [])
            owned = [session.presentation for session in adapter._sessions.values()]
            self.assertTrue(all(call[1:] == (-1, 0, 0) for call in env.app.Presentations.open_calls))
            adapter.close()
            self.assertTrue(all(presentation.closed for presentation in owned))
            self.assertFalse(user.closed)
            self.assertEqual(user.Saved, 0)
            env.app.Quit.assert_not_called()
            env.com.CoUninitialize.assert_called_once()

    def test_refuses_to_take_over_a_presentation_already_open_by_user(self):
        with environment() as env:
            user = Presentation(env.paths["A"])
            env.app.Presentations.items.append(user)
            adapter = powerpoint.PowerPointAdapter(env.show, env.paths)
            with self.assertRaisesRegex(PlaybackError, "already open"):
                adapter.start()
            self.assertFalse(user.closed)
            self.assertEqual(env.app.Presentations.open_calls, [])
            env.app.Quit.assert_not_called()

    def test_missing_com_hwnd_uses_unique_new_native_window_without_title_guessing(self):
        with environment() as env:
            original_open = env.app.Presentations.Open
            def open_without_hwnd(*args):
                presentation = original_open(*args)
                del presentation.window.HWND
                return presentation
            env.app.Presentations.Open = open_without_hwnd
            adapter = powerpoint.PowerPointAdapter(env.show, env.paths)
            self.assertEqual(adapter.start(), {"A": "intro", "B": "intro"})
            self.assertTrue(all(session.native_hwnd is not None for session in adapter._sessions.values()))
            adapter.close()

    def test_reused_frame_without_com_hwnd_is_identified_by_reversible_geometry(self):
        with environment() as env:
            env.show["channels"] = {"A": env.show["channels"]["A"]}
            env.paths = {"A": env.paths["A"]}
            original_open = env.app.Presentations.Open
            def open_without_hwnd(*args):
                presentation = original_open(*args)
                del presentation.window.HWND
                return presentation
            env.app.Presentations.Open = open_without_hwnd
            def reused_frame(_pid=None):
                window = env.app.Presentations.items[0].window
                return [{"hwnd": 777, "pid": 1234, "class": "PPTFrameClass", "bounds": window.bounds}]
            with patch.object(screens, "powerpoint_windows", side_effect=reused_frame):
                adapter = powerpoint.PowerPointAdapter(env.show, env.paths)
                self.assertEqual(adapter.start(), {"A": "intro"})
                self.assertEqual(adapter._sessions["A"].native_hwnd, 777)
                self.assertEqual(env.app.Presentations.items[0].window.bounds, (0, 0, 800, 600))
                adapter.close()

    def test_geometry_challenge_rejects_multiple_moving_frames_and_restores_position(self):
        with environment() as env:
            env.show["channels"] = {"A": env.show["channels"]["A"]}
            env.paths = {"A": env.paths["A"]}
            original_open = env.app.Presentations.Open
            def open_without_hwnd(*args):
                presentation = original_open(*args)
                del presentation.window.HWND
                return presentation
            env.app.Presentations.Open = open_without_hwnd
            def ambiguous_frames(_pid=None):
                window = env.app.Presentations.items[0].window
                return [{"hwnd": hwnd, "pid": 1234, "class": "PPTFrameClass", "bounds": window.bounds}
                        for hwnd in (777, 778)]
            with patch.object(screens, "powerpoint_windows", side_effect=ambiguous_frames):
                adapter = powerpoint.PowerPointAdapter(env.show, env.paths)
                with self.assertRaisesRegex(PlaybackError, "moved 2 native windows"):
                    adapter.start()
                self.assertEqual(env.app.Presentations.items[0].window.bounds, (0, 0, 800, 600))
                env.position.assert_not_called()

    def test_missing_resource_engine_or_display_fails_before_connecting(self):
        for failure in ("file", "engine", "screen"):
            with self.subTest(failure=failure), environment() as env:
                if failure == "file":
                    env.paths["B"].unlink()
                elif failure == "engine":
                    env.show["channels"]["B"]["engine"] = "wps"
                else:
                    env.show["channels"]["B"]["displayId"] = "NOT-CONNECTED"
                adapter = powerpoint.PowerPointAdapter(env.show, env.paths)
                with self.assertRaises(PlaybackError):
                    adapter.start()
                env.client.DispatchEx.assert_not_called()

    def test_partial_preflight_failure_closes_only_owned_documents_without_running_shows(self):
        user = Presentation("C:/user/existing.pptx")
        with environment([user]) as env:
            env.show["channels"]["B"]["slides"]["details"]["slideId"] = 999
            adapter = powerpoint.PowerPointAdapter(env.show, env.paths)
            with self.assertRaisesRegex(PlaybackError, "SlideID 999"):
                adapter.start()
            self.assertFalse(user.closed)
            for presentation in env.app.Presentations.items[1:]:
                self.assertTrue(presentation.closed)
                presentation.SlideShowSettings.Run.assert_not_called()

    def test_missing_bound_shape_is_a_preflight_error(self):
        with environment() as env:
            env.show["channels"]["A"]["slides"]["intro"]["shapes"] = {"bad": {"shapeId": 999}}
            adapter = powerpoint.PowerPointAdapter(env.show, env.paths)
            with self.assertRaisesRegex(PlaybackError, "shape 'bad'"):
                adapter.start()

    def test_original_shape_trigger_is_explicitly_blocked_not_silently_ignored(self):
        with environment() as env:
            env.show["channels"]["A"]["slides"]["intro"]["shapes"] = {"map": {"shapeId": 3}}
            env.show["rules"] = [{"when": {"type": "shapeTriggered", "channel": "A", "slide": "intro", "shape": "map"},
                                  "actions": [{"type": "gotoSlide", "channel": "B", "slide": "details"}]}]
            adapter = powerpoint.PowerPointAdapter(env.show, env.paths)
            with self.assertRaisesRegex(PlaybackError, "shapeTriggered rules"):
                adapter.start()
            self.assertFalse(adapter.inspection["capabilities"]["shapeTriggered"]["supported"])
            for presentation in env.app.Presentations.items:
                presentation.SlideShowSettings.Run.assert_not_called()
                self.assertTrue(presentation.closed)

    def test_inspection_reads_metadata_without_running_a_show_or_requiring_bound_screens(self):
        with environment() as env:
            env.show["channels"]["A"]["displayId"] = "NOT-CONNECTED"
            adapter = powerpoint.PowerPointAdapter(env.show, env.paths)
            report = adapter.inspect()
            self.assertTrue(all(call[1:] == (-1, 0, 0) for call in env.app.Presentations.open_calls))
            effect = report["channels"]["A"]["slides"]["intro"]["interactiveSequences"][0]
            self.assertEqual(effect["triggerShapeId"], 3)
            self.assertEqual(effect["animatedShapeId"], 9)
            for presentation in env.app.Presentations.items:
                presentation.SlideShowSettings.Run.assert_not_called()
                self.assertTrue(presentation.closed)

    def test_verified_command_returns_linked_page_event_without_callback_duplicate(self):
        with environment() as env:
            adapter = powerpoint.PowerPointAdapter(env.show, env.paths)
            adapter.start()
            result = adapter.execute({"type": "gotoSlide", "channel": "B", "slide": "details"}, "chain1")
            self.assertEqual(result.status, "observed")
            self.assertEqual([(event.origin, event.channel, event.slide, event.chain_id) for event in result.events],
                             [("linked", "B", "details", "chain1")])
            adapter._event_sink.OnSlideShowNextSlide(adapter._sessions["B"].window)
            self.assertEqual(adapter.poll(), [])
            adapter.close()

    def test_resetting_current_page_is_not_another_slide_entered_event(self):
        with environment() as env:
            adapter = powerpoint.PowerPointAdapter(env.show, env.paths)
            adapter.start()
            result = adapter.execute({"type": "gotoSlide", "channel": "A", "slide": "intro"}, "chain")
            self.assertEqual(result.status, "observed")
            self.assertEqual(result.events, [])
            self.assertEqual(adapter._sessions["A"].window.View.goto_calls, [(1, -1)])
            adapter.close()

    def test_snapshot_does_not_consume_a_native_page_change(self):
        with environment() as env:
            adapter = powerpoint.PowerPointAdapter(env.show, env.paths)
            adapter.start()
            session = adapter._sessions["A"]
            session.window.View.slide = session.presentation.Slides.Item(2)
            self.assertEqual(adapter.snapshot()["A"], "details")
            events = adapter.poll()
            self.assertEqual([(event.channel, event.slide, event.origin) for event in events], [("A", "details", "external")])
            self.assertEqual(adapter.poll(), [])
            adapter.close()

    def test_health_distinguishes_an_unbound_page_from_a_closed_window(self):
        with environment() as env:
            adapter = powerpoint.PowerPointAdapter(env.show, env.paths)
            adapter.start()
            session = adapter._sessions["A"]
            session.window.View.slide = session.presentation.Slides.Item(3)
            self.assertIsNone(adapter.snapshot()["A"])
            self.assertEqual(adapter.health(), {"A": True, "B": True})
            session.window.View.closed = True
            adapter.poll()
            self.assertEqual(adapter.health(), {"A": False, "B": True})
            adapter.close()
            self.assertEqual(adapter.health(), {"A": False, "B": False})

    def test_end_of_show_is_healthy_without_a_slide_and_gotoslide_recovers_once(self):
        with environment() as env:
            adapter = powerpoint.PowerPointAdapter(env.show, env.paths)
            adapter.start()
            view = adapter._sessions["B"].window.View
            view.slide = view.slides.Item(view.slides.Count)
            view.click = view.GetClickCount()
            view.Next()
            self.assertEqual(view.State, 5)
            self.assertEqual(view.CurrentShowPosition, view.slides.Count + 1)
            self.assertIsNone(adapter.snapshot()["B"])
            self.assertTrue(adapter.health()["B"])
            self.assertEqual(adapter.poll(), [])
            attempted_next = view.next_calls
            click = {"type": "gotoClick", "channel": "B", "slide": "details", "clickIndex": 1}
            self.assertEqual(adapter.execute(click, "click-chain").status, "failed")
            self.assertEqual(view.next_calls, attempted_next)
            self.assertEqual(view.goto_calls, [])
            result = adapter.execute({"type": "gotoSlide", "channel": "B", "slide": "intro"}, "restore-chain")
            self.assertEqual(result.status, "observed")
            self.assertEqual(view.goto_calls, [(1, -1)])
            self.assertEqual(view.State, 1)
            self.assertEqual([(event.origin, event.channel, event.slide, event.chain_id) for event in result.events],
                             [("linked", "B", "intro", "restore-chain")])
            self.assertEqual(adapter.snapshot()["B"], "intro")
            self.assertTrue(adapter.health()["B"])
            self.assertEqual(adapter.poll(), [])
            adapter.close()

    def test_observation_gap_rebuilds_baseline_without_external_catchup(self):
        for state in range(1, 6):
            with self.subTest(state=state), environment() as env:
                adapter = powerpoint.PowerPointAdapter(env.show, env.paths)
                adapter.start()
                view = adapter._sessions["A"].window.View
                view.no_slide = True
                view.state = state
                self.assertIsNone(adapter.snapshot()["A"])
                self.assertTrue(adapter.health()["A"])
                self.assertEqual(adapter.poll(), [])
                view.no_slide = False
                view.state = 1
                view.slide = view.slides.Item(2)
                self.assertEqual(adapter.snapshot()["A"], "details")
                self.assertEqual(adapter.poll(), [])
                view.slide = view.slides.Item(1)
                events = adapter.poll()
                self.assertEqual([(event.channel, event.slide, event.origin) for event in events],
                                 [("A", "intro", "external")])
                self.assertEqual(adapter.poll(), [])
                adapter.close()

    def test_command_verification_retries_reads_during_no_slide_without_resending(self):
        for kind in ("gotoSlide", "gotoClick"):
            with self.subTest(kind=kind), environment() as env:
                adapter = powerpoint.PowerPointAdapter(env.show, env.paths)
                adapter.start()
                adapter.VERIFY_TIMEOUT = 0.2
                view = adapter._sessions["A"].window.View
                if kind == "gotoSlide":
                    view.read_gaps_after_move = 2
                    action = {"type": kind, "channel": "A", "slide": "details"}
                else:
                    view.read_gaps_after_next = 2
                    action = {"type": kind, "channel": "A", "slide": "intro", "clickIndex": 1}
                result = adapter.execute(action, "temporary-gap")
                self.assertEqual(result.status, "observed", result.message)
                self.assertEqual(len(view.goto_calls), 1 if kind == "gotoSlide" else 0)
                self.assertEqual(view.next_calls, 1 if kind == "gotoClick" else 0)
                self.assertEqual(view.click_calls, [])
                self.assertTrue(adapter.health()["A"])
                self.assertEqual(adapter.poll(), [])
                adapter.close()

    def test_verification_timeout_stays_unknown_through_no_slide_and_readable_recovery(self):
        with environment() as env:
            adapter = powerpoint.PowerPointAdapter(env.show, env.paths)
            adapter.start()
            adapter.VERIFY_TIMEOUT = 0
            session = adapter._sessions["A"]
            view = session.window.View
            view.keep_no_slide_after_move = True
            action = {"type": "gotoSlide", "channel": "A", "slide": "details"}
            result = adapter.execute(action, "timeout-chain")
            self.assertEqual(result.status, "unknown")
            self.assertTrue(session.uncertain)
            original_error = session.last_error
            self.assertTrue(original_error)
            self.assertIsNone(adapter.snapshot()["A"])
            self.assertFalse(adapter.health()["A"])
            self.assertTrue(all(event.origin != "external" for event in adapter.poll()))
            self.assertEqual(session.last_error, original_error)
            view.no_slide = False
            view.keep_no_slide_after_move = False
            self.assertTrue(all(event.origin != "external" for event in adapter.poll()))
            self.assertEqual(session.last_error, original_error)
            self.assertIsNone(adapter.snapshot()["A"])
            self.assertFalse(adapter.health()["A"])
            self.assertEqual(adapter.execute(action, "retry-chain").status, "failed")
            self.assertEqual(view.goto_calls, [(2, -1)])
            adapter.close()

    def test_no_slide_never_hides_rpc_closed_or_unowned_windows(self):
        failures = ("different-message", "rpc", "closed", "missing-hwnd", "wrong-path",
                    "invalid-state", "removed-show", "replacement-show")
        for failure in failures:
            with self.subTest(failure=failure), environment() as env:
                adapter = powerpoint.PowerPointAdapter(env.show, env.paths)
                adapter.start()
                session = adapter._sessions["B"]
                presentation, view = session.presentation, session.window.View
                original_path = presentation.FullName
                view.no_slide = True
                view.state = 5
                if failure == "different-message":
                    view.slide_error = NoSlideError("The operation failed for another reason.")
                elif failure == "rpc":
                    view.slide_error = RuntimeError("RPC server is unavailable")
                elif failure == "closed":
                    view.closed = True
                elif failure == "missing-hwnd":
                    presentation.native_visible = False
                elif failure == "wrong-path":
                    presentation.FullName = str(env.paths["B"].with_name("replacement.pptx"))
                elif failure == "invalid-state":
                    view.state = 0
                elif failure == "removed-show":
                    presentation.in_slideshow_collection = False
                else:
                    # Same PID, HWND and path must not authorize a different COM show.
                    presentation.collection_window = Window(session.native_hwnd, View(presentation.Slides), presentation)
                self.assertIsNone(adapter.snapshot()["B"])
                self.assertFalse(adapter.health()["B"])
                view.no_slide, view.closed, view.slide_error, view.state = False, False, None, 1
                presentation.native_visible = True
                presentation.in_slideshow_collection = True
                presentation.collection_window = None
                presentation.FullName = original_path
                self.assertIsNone(adapter.snapshot()["B"])
                self.assertFalse(adapter.health()["B"])
                self.assertEqual(adapter.execute({"type": "gotoSlide", "channel": "B", "slide": "intro"}, "not-rebound").status,
                                 "failed")
                self.assertEqual(view.goto_calls, [])
                self.assertEqual(adapter.poll(), [])
                adapter.close()

    def test_first_readable_page_after_gap_rechecks_original_show_membership(self):
        for replacement in (False, True):
            with self.subTest(replacement=replacement), environment() as env:
                adapter = powerpoint.PowerPointAdapter(env.show, env.paths)
                adapter.start()
                session = adapter._sessions["A"]
                presentation, view = session.presentation, session.window.View
                view.no_slide = True
                self.assertIsNone(adapter.snapshot()["A"])
                self.assertTrue(adapter.health()["A"])
                view.no_slide = False
                view.slide = view.slides.Item(2)
                if replacement:
                    presentation.collection_window = Window(session.native_hwnd, View(presentation.Slides), presentation)
                else:
                    presentation.in_slideshow_collection = False
                self.assertIsNone(adapter.snapshot()["A"])
                self.assertFalse(adapter.health()["A"])
                self.assertEqual(adapter.poll(), [])
                self.assertEqual(view.goto_calls, [])
                adapter.close()

    def test_engine_page_link_recovers_end_screen_without_disabling_target_controls(self):
        with environment() as env:
            env.show["rules"] = [{"when": {"type": "slideEntered", "channel": "A", "slide": "details"},
                                  "actions": [{"type": "gotoSlide", "channel": "B", "slide": "details"}]}]
            adapter = powerpoint.PowerPointAdapter(env.show, env.paths)
            records = []
            engine = Engine(env.show, adapter, records.append)
            engine.set_baseline(adapter.start())
            target = adapter._sessions["B"].window.View
            target.slide = target.slides.Item(target.slides.Count)
            target.click = target.GetClickCount()
            target.Next()
            state = engine.status()["channels"]["B"]
            self.assertEqual(state, {"slide": None, "connected": True, "send": True, "receive": True})
            self.assertEqual(adapter.poll(), [])
            source = adapter._sessions["A"].window.View
            source.slide = source.slides.Item(2)
            for event in adapter.poll():
                engine.handle(event)
            self.assertEqual(target.goto_calls, [(2, -1)])
            self.assertEqual(engine.status()["channels"]["B"],
                             {"slide": "details", "connected": True, "send": True, "receive": True})
            self.assertFalse(any(record["kind"] == "disconnected" for record in records))
            self.assertEqual(adapter.poll(), [])
            adapter.close()

    def test_unknown_command_result_pauses_channel_and_never_becomes_external(self):
        with environment() as env:
            adapter = powerpoint.PowerPointAdapter(env.show, env.paths)
            adapter.start()
            view = adapter._sessions["A"].window.View
            view.fail_after_move = True
            result = adapter.execute({"type": "gotoSlide", "channel": "A", "slide": "details"}, "chain")
            self.assertEqual(result.status, "unknown")
            self.assertIsNone(adapter.snapshot()["A"])
            self.assertEqual([event.origin for event in adapter.poll()], ["unknown"])
            again = adapter.execute({"type": "gotoSlide", "channel": "A", "slide": "intro"}, "chain")
            self.assertEqual(again.status, "failed")
            self.assertEqual(len(view.goto_calls), 1)
            adapter.close()

    def test_click_steps_require_the_declared_page_and_native_click_range(self):
        with environment() as env:
            adapter = powerpoint.PowerPointAdapter(env.show, env.paths)
            adapter.start()
            view = adapter._sessions["A"].window.View
            action = {"type": "gotoClick", "channel": "A", "slide": "details", "clickIndex": 1}
            self.assertEqual(adapter.execute(action, "chain").status, "failed")
            self.assertEqual(view.click_calls, [])
            self.assertEqual(view.next_calls, 0)
            adapter.execute({"type": "gotoSlide", "channel": "A", "slide": "details"}, "chain")
            self.assertEqual(adapter.execute(action, "chain").status, "observed")
            action["clickIndex"] = 3
            self.assertEqual(adapter.execute(action, "chain").status, "failed")
            self.assertEqual(view.click_calls, [])
            self.assertEqual(view.next_calls, 1)
            adapter.close()

    def test_click_step_preflight_uses_next_without_requiring_gotoclick(self):
        for has_next in (True, False):
            with self.subTest(has_next=has_next), environment() as env:
                env.show["rules"] = [{"when": {"type": "slideEntered", "channel": "B", "slide": "intro"},
                                      "actions": [{"type": "gotoClick", "channel": "A", "slide": "intro", "clickIndex": 1}]}]
                original_open = env.app.Presentations.Open
                def open_with_limited_view(*args):
                    presentation = original_open(*args)
                    presentation.window.View.GotoClick = None
                    if not has_next:
                        presentation.window.View.Next = None
                    return presentation
                env.app.Presentations.Open = open_with_limited_view
                adapter = powerpoint.PowerPointAdapter(env.show, env.paths)
                if has_next:
                    self.assertEqual(adapter.start(), {"A": "intro", "B": "intro"})
                    adapter.close()
                else:
                    with self.assertRaisesRegex(PlaybackError, "limited-next-click"):
                        adapter.start()

    def test_click_replay_skipping_backward_and_out_of_range_do_not_send_native_commands(self):
        with environment() as env:
            adapter = powerpoint.PowerPointAdapter(env.show, env.paths)
            adapter.start()
            view = adapter._sessions["A"].window.View
            for current, requested in ((0, 2), (1, 1), (2, 1), (2, 3), (0, 0), (0, True)):
                with self.subTest(current=current, requested=requested):
                    view.click = current
                    action = {"type": "gotoClick", "channel": "A", "slide": "intro", "clickIndex": requested}
                    self.assertEqual(adapter.execute(action, "chain").status, "failed")
                    self.assertEqual(view.next_calls, 0)
                    self.assertEqual(view.click_calls, [])
                    self.assertEqual(view.goto_calls, [])
                    self.assertTrue(adapter.health()["A"])
            adapter.close()

    def test_click_steps_use_exactly_one_next_per_step_and_never_advance_past_click_count(self):
        with environment() as env:
            log = []
            adapter = powerpoint.PowerPointAdapter(env.show, env.paths, log=log.append)
            adapter.start()
            view = adapter._sessions["A"].window.View
            action = {"type": "gotoClick", "channel": "A", "slide": "intro", "clickIndex": 1}
            for index in (1, 2):
                action["clickIndex"] = index
                result = adapter.execute(action, "chain")
                self.assertEqual(result.status, "observed")
                self.assertIn("limited-next-click", result.message)
                self.assertEqual(result.events, [])
                self.assertEqual(view.next_calls, index)
                self.assertEqual(view.Slide.SlideID, 256)
            action["clickIndex"] = 3
            self.assertEqual(adapter.execute(action, "chain").status, "failed")
            self.assertEqual(view.next_calls, 2)
            self.assertEqual(view.Slide.SlideID, 256)
            self.assertEqual(view.click_calls, [])
            commands = [entry for entry in log if entry["kind"] == "command-observed"]
            self.assertEqual(len(commands), 2)
            self.assertTrue(all(entry["control"] == "limited-next-click" for entry in commands))
            adapter.close()

    def test_next_that_changes_page_is_unknown_even_if_click_index_matches(self):
        with environment() as env:
            adapter = powerpoint.PowerPointAdapter(env.show, env.paths)
            adapter.start()
            adapter.VERIFY_TIMEOUT = 0
            view = adapter._sessions["A"].window.View
            def unexpected_next():
                view.next_calls += 1
                view.slide = view.slides.Item(2)
                view.click = 1
            view.Next = unexpected_next
            action = {"type": "gotoClick", "channel": "A", "slide": "intro", "clickIndex": 1}
            self.assertEqual(adapter.execute(action, "chain").status, "unknown")
            self.assertFalse(adapter.health()["A"])
            self.assertEqual(adapter.execute(action, "chain").status, "failed")
            self.assertEqual(view.next_calls, 1)
            self.assertEqual(view.click_calls, [])
            adapter.close()

    def test_raw_nextclick_diagnostics_are_not_claimed_as_shape_events(self):
        with environment() as env:
            log = []
            adapter = powerpoint.PowerPointAdapter(env.show, env.paths, log=log.append)
            adapter.start()
            session = adapter._sessions["A"]
            effect = session.presentation.Slides.Item(1).TimeLine.InteractiveSequences.Item(1).Item(1)
            adapter._event_sink.OnSlideShowNextClick(session.window, effect)
            diagnostic = next(item for item in log if item.get("event") == "SlideShowNextClick")
            self.assertEqual(diagnostic["channel"], "A")
            self.assertEqual(diagnostic["triggerShapeId"], 3)
            self.assertEqual(diagnostic["animatedShapeId"], 9)
            self.assertEqual(adapter.poll(), [])
            adapter.close()

    def test_navigate_is_an_explicit_external_input_and_cannot_double_emit(self):
        with environment() as env:
            adapter = powerpoint.PowerPointAdapter(env.show, env.paths)
            adapter.start()
            events = adapter.navigate("A", "details")
            self.assertEqual([event.origin for event in events], ["external"])
            self.assertEqual(adapter.poll(), [])
            adapter.close()

    def test_wrong_thread_cannot_use_com_session(self):
        with environment() as env:
            adapter = powerpoint.PowerPointAdapter(env.show, env.paths)
            adapter.start()
            failures = []
            def other_thread():
                try:
                    adapter.poll()
                except PlaybackError as exc:
                    failures.append(str(exc))
            thread = threading.Thread(target=other_thread)
            thread.start()
            thread.join()
            self.assertEqual(len(failures), 1)
            self.assertIn("STA thread", failures[0])
            adapter.close()

    def test_disconnected_screen_pauses_only_its_channel(self):
        with environment() as env:
            adapter = powerpoint.PowerPointAdapter(env.show, env.paths)
            adapter.start()
            env.monitors.return_value = [DISPLAYS[0]]
            adapter._next_display_check = 0
            adapter.poll()
            self.assertEqual(adapter.snapshot(), {"A": "intro", "B": None})
            adapter.close()

    def test_rehearsal_rejects_missing_explicit_display_before_opening_office(self):
        with environment() as env:
            env.monitors.return_value = [DISPLAYS[0]]
            env.show["channels"]["A"]["displayId"] = "UNAVAILABLE-A"
            adapter = powerpoint.PowerPointAdapter(env.show, env.paths, rehearsal=True)
            with self.assertRaisesRegex(PlaybackError, "missing"):
                adapter.start()
            env.client.DispatchEx.assert_not_called()

    def test_rehearsal_tiles_explicit_shared_screen_without_changing_show_type(self):
        with environment() as env:
            for config in env.show["channels"].values():
                config["displayId"] = "D1"
            logs = []
            adapter = powerpoint.PowerPointAdapter(env.show, env.paths, rehearsal=True, log=logs.append)
            adapter.start()
            self.assertTrue(any(item["kind"] == "rehearsal" for item in logs))
            rectangles = [call.args[1] for call in env.position.call_args_list]
            self.assertEqual(len(rectangles), 2)
            self.assertLessEqual(rectangles[0][2], rectangles[1][0])
            self.assertTrue(all(not call.kwargs["borderless"] for call in env.position.call_args_list))
            self.assertTrue(all(p.SlideShowSettings.writes == [] for p in env.app.Presentations.items))
            adapter.close()

    def test_omitted_playback_and_display_leave_all_native_settings_and_geometry_untouched(self):
        with environment() as env:
            for config in env.show["channels"].values():
                config.pop("displayId")
            original_open = env.app.Presentations.Open
            def open_native(*args):
                presentation = original_open(*args)
                presentation.SlideShowSettings.ShowType = 1
                presentation.SlideShowSettings.LoopUntilStopped = -1
                presentation.SlideShowSettings.ShowWithAnimation = 0
                presentation.SlideShowSettings.ShowWithNarration = 0
                presentation.SlideShowSettings.writes.clear()
                return presentation
            env.app.Presentations.Open = open_native
            adapter = powerpoint.PowerPointAdapter(env.show, env.paths)
            adapter.start()
            env.position.assert_not_called()
            self.assertEqual(adapter._display_ids, {})
            self.assertTrue(all(p.SlideShowSettings.writes == [] for p in env.app.Presentations.items))
            self.assertTrue(all(p.window.bounds == (0, 0, 800, 600) for p in env.app.Presentations.items))
            adapter.close()

    def test_only_explicit_playback_overrides_are_written_with_native_values(self):
        with environment() as env:
            env.show["channels"]["A"]["playback"] = {
                "showType": "window", "loop": True, "timings": False,
                "animations": False, "narration": True, "presenterView": False, "scrollbar": True,
            }
            env.show["channels"]["B"]["playback"] = {"narration": False}
            adapter = powerpoint.PowerPointAdapter(env.show, env.paths)
            adapter.start()
            settings_a = adapter._sessions["A"].presentation.SlideShowSettings
            settings_b = adapter._sessions["B"].presentation.SlideShowSettings
            self.assertEqual(settings_a.writes, [("ShowType", 2), ("LoopUntilStopped", -1),
                ("AdvanceMode", 1), ("ShowWithAnimation", 0), ("ShowWithNarration", -1),
                ("ShowPresenterView", 0), ("ShowScrollbar", -1)])
            self.assertEqual(settings_b.writes, [("ShowWithNarration", 0)])
            adapter.close()

    def test_rehearsal_inherits_each_window_native_screen_instead_of_using_primary(self):
        with environment() as env:
            for config in env.show["channels"].values():
                config.pop("displayId")
            original_open = env.app.Presentations.Open
            def open_on_native_screen(*args):
                presentation = original_open(*args)
                if Path(args[0]).stem == "B":
                    presentation.window.Left = -1100
                return presentation
            env.app.Presentations.Open = open_on_native_screen
            adapter = powerpoint.PowerPointAdapter(env.show, env.paths, rehearsal=True)
            adapter.start()
            self.assertEqual(adapter._display_ids, {"A": "D1", "B": "D2"})
            self.assertEqual(adapter._sessions["A"].window.bounds, (0, 0, 1200, 760))
            self.assertEqual(adapter._sessions["B"].window.bounds, (-1200, 0, 0, 800))
            adapter.close()

    def test_rehearsal_preserves_inherited_speaker_and_tiles_only_window2(self):
        with environment() as env:
            for config in env.show["channels"].values():
                config.pop("displayId")
            original_open = env.app.Presentations.Open
            def open_mixed_types(*args):
                presentation = original_open(*args)
                if Path(args[0]).stem == "A":
                    presentation.SlideShowSettings.ShowType = 1
                    presentation.SlideShowSettings.writes.clear()
                return presentation
            env.app.Presentations.Open = open_mixed_types
            adapter = powerpoint.PowerPointAdapter(env.show, env.paths, rehearsal=True)
            adapter.start()
            self.assertEqual(adapter._sessions["A"].window.bounds, (0, 0, 800, 600))
            self.assertEqual(adapter._sessions["A"].show_type, 1)
            self.assertEqual(adapter._tiled_channels, {"B"})
            self.assertEqual(adapter._sessions["B"].window.bounds, (0, 0, 1200, 760))
            self.assertTrue(all(p.SlideShowSettings.writes == [] for p in env.app.Presentations.items))
            adapter.close()

    def test_rehearsal_does_not_tile_window_types_reporting_actual_fullscreen(self):
        for show_type in (2, 4):
            with self.subTest(show_type=show_type), environment() as env:
                for config in env.show["channels"].values():
                    config.pop("displayId")
                original_open = env.app.Presentations.Open
                def open_actual_fullscreen(*args):
                    presentation = original_open(*args)
                    if Path(args[0]).stem == "A":
                        presentation.SlideShowSettings.ShowType = show_type
                        presentation.SlideShowSettings.writes.clear()
                        presentation.window.full_screen_override = -1
                        presentation.window.Width, presentation.window.Height = 1200, 800
                    return presentation
                env.app.Presentations.Open = open_actual_fullscreen
                adapter = powerpoint.PowerPointAdapter(env.show, env.paths, rehearsal=True)
                adapter.start()
                self.assertTrue(adapter._sessions["A"].full_screen)
                self.assertEqual(adapter._sessions["A"].window.bounds, (0, 0, 1200, 800))
                self.assertEqual(adapter._tiled_channels, {"B"})
                self.assertEqual(adapter._sessions["B"].window.bounds, (0, 0, 1200, 760))
                self.assertTrue(all(call.args[0] != adapter._sessions["A"].native_hwnd
                                    for call in env.position.call_args_list))
                self.assertTrue(all(p.SlideShowSettings.writes == [] for p in env.app.Presentations.items))
                adapter.close()

    def test_normal_explicit_screen_moves_window_without_resizing_and_allows_shared_screen(self):
        with environment() as env:
            env.show["channels"]["A"]["displayId"] = "D2"
            adapter = powerpoint.PowerPointAdapter(env.show, env.paths)
            adapter.start()
            self.assertEqual(adapter._sessions["A"].window.bounds, (-1200, 0, -400, 600))
            self.assertEqual(adapter._sessions["B"].window.bounds, (-1200, 0, -400, 600))
            self.assertTrue(all(call.kwargs["borderless"] is False for call in env.position.call_args_list))
            adapter.close()

    def test_explicit_fullscreen_display_is_verified_without_rehearsal_tiling(self):
        with environment() as env:
            env.show["channels"]["B"]["playback"] = {"showType": "kiosk", "timings": True, "loop": False}
            adapter = powerpoint.PowerPointAdapter(env.show, env.paths, rehearsal=True)
            adapter.start()
            self.assertEqual(adapter._sessions["B"].window.bounds, (-1200, 0, 0, 800))
            self.assertEqual(adapter._sessions["B"].show_type, 3)
            self.assertNotIn("B", adapter._tiled_channels)
            self.assertEqual(adapter._sessions["B"].presentation.SlideShowSettings.writes,
                             [("ShowType", 3), ("LoopUntilStopped", 0), ("AdvanceMode", 2)])
            adapter.close()

    def test_ignored_explicit_screen_placement_is_an_error_not_silent_fallback(self):
        with environment() as env:
            env.position.side_effect = None
            adapter = powerpoint.PowerPointAdapter(env.show, env.paths)
            adapter.VERIFY_TIMEOUT = 0
            with self.assertRaisesRegex(PlaybackError, "did not retain"):
                adapter.start()
            self.assertTrue(all(p.closed for p in env.app.Presentations.items))

    def test_monitor_layout_change_preserves_explicit_window_size_and_styles(self):
        with environment() as env:
            adapter = powerpoint.PowerPointAdapter(env.show, env.paths)
            adapter.start()
            env.monitors.return_value[1]["bounds"] = (1200, 0, 2400, 800)
            adapter._next_display_check = 0
            adapter.poll()
            self.assertEqual(adapter._sessions["B"].window.bounds, (1200, 0, 2000, 600))
            self.assertTrue(all(call.kwargs["borderless"] is False for call in env.position.call_args_list))
            adapter.close()


if __name__ == "__main__":
    unittest.main()
