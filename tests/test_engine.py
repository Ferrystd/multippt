"""Behavioral scheduler tests using virtual pages, without Office or a screen."""

import copy
import unittest

from multippt.engine import Engine, MAX_ACTIONS_PER_CHAIN
from multippt.models import ActionResult, Event, PlaybackError
from multippt.simulated import SimulatedAdapter


def show_with(rules):
    return {"channels": {
        channel: {"deck": channel + ".pptx", "displayId": "DISPLAY-" + channel,
                  "slides": {"idle": {"slideId": 256, "shapes": {"button": {"shapeId": 7}}},
                             "cue": {"slideId": 257, "shapes": {"button": {"shapeId": 7}}}}}
        for channel in ("A", "B", "C")}, "rules": rules}


def slide(channel, page="cue", reset=True):
    return {"type": "gotoSlide", "channel": channel, "slide": page, "resetAnimations": reset}


def click(channel, index=1, page="idle"):
    return {"type": "gotoClick", "channel": channel, "slide": page, "clickIndex": index}


def rule(source, actions, page="idle", event_type="shapeTriggered", **options):
    when = {"type": event_type, "channel": source, "slide": page}
    if event_type == "shapeTriggered":
        when["shape"] = "button"
    result = {"when": when, "actions": actions}
    result.update(options)
    return result


class EngineTests(unittest.TestCase):
    def make_engine(self, rules, adapter_class=SimulatedAdapter):
        show = show_with(rules)
        adapter = adapter_class(show)
        records = []
        engine = Engine(show, adapter, records.append)
        engine.set_baseline(adapter.start())
        return engine, adapter, records

    def trigger(self, engine, adapter, channel="A", page="idle"):
        events = adapter.trigger(channel, page, "button")
        for event in events:
            engine.handle(event)
        return events[0]

    def test_baseline_never_triggers_and_simulation_lifecycle_is_explicit(self):
        engine, adapter, _ = self.make_engine([rule("A", [slide("B")], event_type="slideEntered")])
        self.assertEqual(adapter.actions, [])
        self.assertEqual(engine.status()["channels"]["A"]["slide"], "idle")
        self.assertEqual(adapter.navigate("A", "idle"), [])
        self.assertEqual(adapter.poll(), [])
        with self.assertRaises(PlaybackError):
            adapter.trigger("A", "cue", "button")
        adapter.close()
        self.assertTrue(all(page is None for page in adapter.snapshot().values()))
        self.assertTrue(all(not connected for connected in adapter.health().values()))
        with self.assertRaises(PlaybackError):
            adapter.navigate("A", "cue")

    def test_status_refreshes_page_changes_without_running_rules(self):
        engine, adapter, _ = self.make_engine([
            rule("A", [slide("B")], page="cue", event_type="slideEntered")])
        adapter.navigate("A", "cue")  # The native poller may not emit this observation.
        self.assertEqual(engine.status()["channels"]["A"]["slide"], "cue")
        self.assertEqual(adapter.actions, [])
        adapter._pages["A"] = None  # A live window may display an unmapped slide.
        state = engine.status()["channels"]["A"]
        self.assertIsNone(state["slide"])
        self.assertTrue(state["connected"])

    def test_health_disconnects_once_and_does_not_revive_an_old_session(self):
        class HealthAdapter(SimulatedAdapter):
            offline = False
            def health(self):
                result = super().health()
                if self.offline:
                    result["B"] = False
                return result
        engine, adapter, records = self.make_engine([], HealthAdapter)
        adapter.offline = True
        state = engine.status()["channels"]["B"]
        self.assertEqual(state, {"slide": None, "send": False, "receive": False, "connected": False})
        engine.status()
        self.assertEqual(len([item for item in records if item["kind"] == "disconnected"]), 1)
        adapter.offline = False
        self.assertFalse(engine.status()["channels"]["B"]["connected"])

    def test_legacy_snapshot_none_stays_connected_but_missing_channel_disconnects(self):
        class LegacyAdapter:
            def __init__(self, show):
                self.simulated = SimulatedAdapter(show)
            def start(self):
                return self.simulated.start()
            def snapshot(self):
                return self.simulated.snapshot()
        engine, adapter, _ = self.make_engine([], LegacyAdapter)
        adapter.simulated._pages["B"] = None
        self.assertTrue(engine.status()["channels"]["B"]["connected"])
        del adapter.simulated._pages["B"]
        self.assertFalse(engine.status()["channels"]["B"]["connected"])

    def test_target_disconnected_during_dispatch_refresh_is_never_executed(self):
        class ClosingAdapter(SimulatedAdapter):
            snapshot_calls = 0
            def snapshot(self):
                self.snapshot_calls += 1
                return super().snapshot()
            def health(self):
                result = super().health()
                if self.snapshot_calls >= 2:
                    result["B"] = False
                return result
        engine, adapter, _ = self.make_engine([rule("A", [slide("B"), slide("C")])], ClosingAdapter)
        adapter.snapshot_calls = 0
        self.trigger(engine, adapter)
        self.assertEqual([item["action"]["channel"] for item in adapter.actions], ["C"])
        self.assertFalse(engine.status()["channels"]["B"]["connected"])

    def test_peer_cycle_finishes_each_rule_once_in_one_chain(self):
        rules = [rule("A", [slide("B")], "cue", "slideEntered", acceptLinkedEvents=True),
                 rule("B", [slide("C")], "cue", "slideEntered", acceptLinkedEvents=True),
                 rule("C", [slide("A", "idle")], "cue", "slideEntered", acceptLinkedEvents=True),
                 rule("A", [slide("A")], "idle", "slideEntered", acceptLinkedEvents=True)]
        engine, adapter, records = self.make_engine(rules)
        for event in adapter.navigate("A", "cue"):
            engine.handle(event)
        self.assertEqual([item["action"]["channel"] for item in adapter.actions], ["B", "C", "A", "A"])
        self.assertEqual(len({item["chain_id"] for item in adapter.actions}), 1)
        self.assertEqual(adapter.snapshot(), {"A": "cue", "B": "cue", "C": "cue"})
        self.assertFalse(any(item["kind"] == "chain_limit" for item in records))

    def test_self_actions_do_not_change_conditions_already_matched(self):
        rules = [rule("A", [slide("A")]),
                 rule("A", [slide("B")], conditions=[{"channel": "A", "slide": "idle"}])]
        engine, adapter, _ = self.make_engine(rules)
        self.trigger(engine, adapter)
        self.assertEqual([item["action"]["channel"] for item in adapter.actions], ["A", "B"])
        self.assertEqual(adapter.snapshot()["B"], "cue")

    def test_priority_selects_whole_target_group_with_stable_ties(self):
        rules = [rule("A", [click("B", 1), slide("C")]),
                 rule("A", [slide("B"), click("B", 2, "cue")], priority=10),
                 rule("A", [slide("B", "idle")], priority=10)]
        engine, adapter, records = self.make_engine(rules)
        self.trigger(engine, adapter)
        self.assertEqual([item["action"] for item in adapter.actions], [slide("B"), click("B", 2, "cue"), slide("C")])
        self.assertEqual({item["rule_index"] for item in records if item["kind"] == "target_suppressed"}, {0, 2})

    def test_failed_or_unknown_target_does_not_replay_or_block_other_target(self):
        for outcome in ("failed", "unknown"):
            with self.subTest(outcome=outcome):
                class UncertainAdapter(SimulatedAdapter):
                    def execute(self, action, chain_id):
                        result = super().execute(action, chain_id)
                        if action["channel"] == "B":
                            self.actions[-1]["status"] = outcome
                            return ActionResult(outcome, "injected outcome", result.events)
                        return result
                rules = [rule("A", [slide("B"), click("B", 1, "cue"), slide("C")]),
                         rule("B", [slide("A")], "cue", "slideEntered", acceptLinkedEvents=True)]
                engine, adapter, records = self.make_engine(rules, UncertainAdapter)
                self.trigger(engine, adapter)
                self.assertEqual([item["action"]["channel"] for item in adapter.actions], ["B", "C"])
                self.assertEqual(engine.status()["channels"]["B"]["slide"], "cue")
                self.assertEqual(adapter.snapshot()["A"], "idle")
                failed = [item for item in records if item["kind"] == "action_result" and item["status"] == outcome]
                self.assertEqual(failed[0]["attempts"], 1)

    def test_click_requires_current_page_and_does_not_implicitly_navigate(self):
        engine, adapter, records = self.make_engine([
            rule("A", [click("B", page="cue"), slide("B"), slide("C")])])
        self.trigger(engine, adapter)
        self.assertEqual([item["action"] for item in adapter.actions], [slide("C")])
        self.assertEqual(adapter.snapshot()["B"], "idle")
        self.assertTrue(any(item.get("reason") == "gotoClick_page_precondition" for item in records))

    def test_noop_slide_is_skipped_but_repeated_clicks_and_reset_are_not(self):
        engine, adapter, _ = self.make_engine([
            rule("A", [slide("B", "idle", False), click("B"), click("B"), slide("B", "idle", True)])])
        self.trigger(engine, adapter)
        self.assertEqual([item["action"] for item in adapter.actions], [click("B"), click("B"), slide("B", "idle", True)])

    def test_same_event_is_deduplicated_but_new_real_click_runs_again(self):
        engine, adapter, _ = self.make_engine([rule("A", [click("B")])])
        event = self.trigger(engine, adapter)
        engine.handle(event)
        self.assertEqual(len(adapter.actions), 1)
        self.trigger(engine, adapter)
        self.assertEqual(len(adapter.actions), 2)
        self.assertNotEqual(adapter.actions[0]["chain_id"], adapter.actions[1]["chain_id"])

    def test_unknown_origin_or_unknown_linked_chain_never_creates_a_chain(self):
        engine, adapter, _ = self.make_engine([rule("A", [click("B")], acceptLinkedEvents=True)])
        engine.handle(Event("shapeTriggered", "A", "idle", "button", origin="unknown"))
        engine.handle(Event("shapeTriggered", "A", "idle", "button", origin="linked", chain_id="expired"))
        self.assertEqual(adapter.actions, [])
        self.assertEqual(engine.status()["retained_chains"], 0)
        engine.handle(Event("shapeTriggered", "A", "idle", "button", origin="external", chain_id="expired"))
        self.assertEqual(len(adapter.actions), 1)
        self.assertNotEqual(adapter.actions[0]["chain_id"], "expired")

    def test_pause_and_send_receive_controls_drop_without_replaying(self):
        engine, adapter, _ = self.make_engine([rule("A", [click("B")])])
        engine.set_paused(True)
        paused_event = self.trigger(engine, adapter)
        for event in adapter.navigate("A", "cue"):
            engine.handle(event)
        self.assertEqual(engine.status()["channels"]["A"]["slide"], "cue")
        for event in adapter.navigate("A", "idle"):
            engine.handle(event)
        engine.set_paused(False)
        engine.handle(paused_event)
        self.assertEqual(adapter.actions, [])
        for channel, direction in (("A", "send"), ("B", "receive")):
            engine.set_channel(channel, **{direction: False})
            ignored = self.trigger(engine, adapter)
            engine.set_channel(channel, **{direction: True})
            engine.handle(ignored)
            self.assertEqual(adapter.actions, [])
        self.trigger(engine, adapter)
        self.assertEqual(len(adapter.actions), 1)

    def test_old_linked_events_after_channel_takeover_are_not_resumed(self):
        rules = [rule("A", [click("B")]), rule("B", [click("C")], acceptLinkedEvents=True)]
        engine, adapter, _ = self.make_engine(rules)
        self.trigger(engine, adapter)
        old_chain = adapter.actions[0]["chain_id"]
        engine.set_channel("B", send=False)
        engine.set_channel("B", send=True)
        engine.handle(Event("shapeTriggered", "B", "idle", "button", origin="linked", chain_id=old_chain))
        self.assertEqual(len(adapter.actions), 1)
        self.trigger(engine, adapter, "B")
        self.assertEqual(len(adapter.actions), 2)

    def test_disconnect_isolated_and_rebinding_does_not_move_other_pages(self):
        engine, adapter, _ = self.make_engine([rule("A", [slide("B"), slide("C")])])
        engine.disconnect("B")
        self.trigger(engine, adapter)
        self.assertEqual([item["action"]["channel"] for item in adapter.actions], ["C"])
        self.assertEqual(engine.status()["channels"]["B"], {"slide": None, "send": False, "receive": False, "connected": False})
        with self.assertRaises(PlaybackError):
            engine.set_channel("B", receive=True)
        before = adapter.snapshot()
        engine.set_baseline(before)
        engine.set_channel("B", send=True, receive=True)
        self.assertEqual(adapter.snapshot(), before)
        self.assertEqual(len(adapter.actions), 1)

    def test_cache_bounds_and_evicted_chain_cannot_be_resurrected(self):
        rules = [rule("A", [click("B")]), rule("B", [click("C")], acceptLinkedEvents=True)]
        engine, adapter, _ = self.make_engine(rules)
        engine.MAX_RETAINED_CHAINS = 2
        engine.MAX_REMEMBERED_EVENTS = 3
        self.trigger(engine, adapter)
        expired = adapter.actions[0]["chain_id"]
        for _ in range(4):
            self.trigger(engine, adapter)
        engine.handle(Event("shapeTriggered", "B", "idle", "button", origin="linked", chain_id=expired))
        self.assertEqual(len(adapter.actions), 5)
        self.assertEqual(engine.status()["retained_chains"], 2)
        self.assertEqual(engine.status()["remembered_events"], 3)

    def test_action_limit_counts_attempts_and_new_external_event_gets_new_budget(self):
        engine, adapter, records = self.make_engine([rule("A", [click("B") for _ in range(70)])])
        self.trigger(engine, adapter)
        self.assertEqual(len(adapter.actions), MAX_ACTIONS_PER_CHAIN)
        self.assertEqual(len([item for item in records if item["kind"] == "chain_limit"]), 1)
        self.trigger(engine, adapter)
        self.assertEqual(len(adapter.actions), 2 * MAX_ACTIONS_PER_CHAIN)

    def test_reentrant_external_events_wait_in_fifo_until_current_event_finishes(self):
        rules = [rule("A", [click("B", 1), click("B", 2)]), rule("C", [click("B", 3)])]
        engine, adapter, records = self.make_engine(rules)
        fired = []
        def log(record):
            records.append(record)
            if record["kind"] == "action_result" and not fired:
                fired.append(True)
                self.trigger(engine, adapter, "C")
        engine.log = log
        self.trigger(engine, adapter)
        self.assertEqual([item["action"]["clickIndex"] for item in adapter.actions], [1, 2, 3])

    def test_controls_during_dispatch_do_not_defer_events_until_after_resume(self):
        for control, expected in (("pause", [1]), ("send", [1, 2]), ("receive", [1])):
            with self.subTest(control=control):
                rules = [rule("A", [click("B", 1), click("B", 2)]), rule("C", [click("B", 3)])]
                engine, adapter, _ = self.make_engine(rules)
                fired = []
                def log(record):
                    if record["kind"] != "action_result" or fired:
                        return
                    fired.append(True)
                    if control == "pause":
                        engine.set_paused(True)
                        self.trigger(engine, adapter, "C")
                        engine.set_paused(False)
                    elif control == "send":
                        engine.set_channel("C", send=False)
                        self.trigger(engine, adapter, "C")
                        engine.set_channel("C", send=True)
                    else:
                        engine.set_channel("B", receive=False)
                        self.trigger(engine, adapter, "C")
                        engine.set_channel("B", receive=True)
                engine.log = log
                self.trigger(engine, adapter)
                self.assertEqual([item["action"]["clickIndex"] for item in adapter.actions], expected)

    def test_configuration_and_status_are_copied_and_unknown_condition_fails(self):
        rules = [rule("A", [slide("B")], conditions=[{"channel": "C", "slide": "idle"}])]
        source_show = show_with(rules)
        adapter = SimulatedAdapter(source_show)
        engine = Engine(source_show, adapter)
        engine.set_baseline(adapter.start())
        source_show["rules"][0]["actions"][0]["channel"] = "C"
        adapter._pages["C"] = None
        self.trigger(engine, adapter)
        self.assertEqual(adapter.actions, [])
        adapter._pages["C"] = "idle"
        self.trigger(engine, adapter)
        self.assertEqual(adapter.actions[0]["action"]["channel"], "B")
        status = engine.status()
        status["channels"]["A"]["send"] = False
        self.assertTrue(engine.status()["channels"]["A"]["send"])


if __name__ == "__main__":
    unittest.main()
