"""Synchronous, adapter-independent event scheduling for one show snapshot."""

import copy
from collections import OrderedDict, deque
from dataclasses import replace
from uuid import uuid4

from .models import ActionResult, PlaybackError


MAX_ACTIONS_PER_CHAIN = 64


class _Chain:
    def __init__(self, epochs):
        self.epochs = dict(epochs)
        self.rules = set()
        self.attempts = 0
        self.halted = False


class Engine:
    """Call from one control thread; reentrant handle calls enter the same FIFO."""

    MAX_RETAINED_CHAINS = 256
    MAX_REMEMBERED_EVENTS = 4096

    def __init__(self, show, adapter, log=None):
        self.show = copy.deepcopy(show)
        self.adapter = adapter
        self.log = log or (lambda record: None)
        self._channels = {
            channel: {"slide": None, "send": True, "receive": True, "connected": True}
            for channel in self.show["channels"]}
        self._epochs = {channel: 0 for channel in self._channels}
        self._paused = False
        self._queue = deque()
        self._processing = False
        self._chains = OrderedDict()
        self._seen = OrderedDict()

    def _emit(self, kind, **fields):
        record = {"kind": kind}
        record.update(copy.deepcopy(fields))
        self.log(record)

    def _channel(self, channel):
        if channel not in self._channels:
            raise PlaybackError("Unknown channel: {}".format(channel))
        return self._channels[channel]

    def _page(self, channel, slide):
        return slide if slide in self.show["channels"][channel]["slides"] else None

    def _refresh(self):
        try:
            pages = self.adapter.snapshot()
            if not isinstance(pages, dict):
                raise PlaybackError("snapshot must return a channel-to-slide mapping")
            health_method = getattr(self.adapter, "health", None)
            if callable(health_method):
                health = health_method()
                if not isinstance(health, dict):
                    raise PlaybackError("health must return a channel-to-connected mapping")
            else:
                # Legacy adapters cannot distinguish an unmapped slide from a
                # live window; only an absent channel proves disconnection here.
                health = {channel: channel in pages for channel in self._channels}
        except Exception as exc:
            for state in self._channels.values():
                state["slide"] = None
            self._emit("snapshot_failed", message=str(exc))
            return
        for channel, state in self._channels.items():
            if state["connected"] and health.get(channel) is False:
                self.disconnect(channel)
            state["slide"] = self._page(channel, pages.get(channel)) if state["connected"] else None

    def set_baseline(self, pages):
        """Install observed session state without interpreting it as an event."""
        self._queue.clear()
        self._chains.clear()
        for channel, state in self._channels.items():
            self._epochs[channel] += 1
            state["slide"] = self._page(channel, pages.get(channel))
            state["connected"] = channel in pages
        self._emit("baseline", pages={key: value["slide"] for key, value in self._channels.items()})

    def set_paused(self, paused):
        paused = bool(paused)
        if paused == self._paused:
            return
        self._paused = paused
        if paused:
            self._queue.clear()
            self._chains.clear()
        self._refresh()
        self._emit("paused", paused=paused)

    def set_channel(self, channel, send=None, receive=None):
        state = self._channel(channel)
        if not state["connected"] and (send is True or receive is True):
            raise PlaybackError("Rebind the disconnected channel before enabling it")
        changed = False
        for key, value in (("send", send), ("receive", receive)):
            if value is not None and state[key] != bool(value):
                state[key] = bool(value)
                changed = True
        if changed:
            self._epochs[channel] += 1
            self._queue = deque(item for item in self._queue if item[0].channel != channel)
            self._refresh()
            self._emit("channel_control", channel=channel, send=state["send"], receive=state["receive"])

    def disconnect(self, channel):
        state = self._channel(channel)
        self._epochs[channel] += 1
        state.update(slide=None, send=False, receive=False, connected=False)
        self._queue = deque(item for item in self._queue if item[0].channel != channel)
        self._emit("disconnected", channel=channel)

    def status(self):
        self._refresh()
        return {"paused": self._paused, "channels": copy.deepcopy(self._channels),
                "retained_chains": len(self._chains), "remembered_events": len(self._seen)}

    def _enqueue(self, event):
        if event.event_id in self._seen:
            self._emit("event_ignored", event_id=event.event_id, reason="duplicate")
            return
        self._seen[event.event_id] = None
        while len(self._seen) > self.MAX_REMEMBERED_EVENTS:
            self._seen.popitem(last=False)
        state = self._channels.get(event.channel)
        if self._paused or (state is not None and (not state["connected"] or not state["send"])):
            self._refresh()
            self._ignore(event, "paused_or_sending_disabled")
            return
        self._queue.append((copy.deepcopy(event), dict(self._epochs)))

    def handle(self, event):
        self._enqueue(event)
        if self._processing:
            return
        self._processing = True
        try:
            while self._queue:
                event, received_epochs = self._queue.popleft()
                self._process(event, received_epochs)
        finally:
            self._processing = False

    def _ignore(self, event, reason):
        self._emit("event_ignored", event_id=event.event_id, channel=event.channel, reason=reason)

    def _process(self, event, received_epochs):
        if event.channel not in self._channels:
            self._ignore(event, "unknown_channel")
            return
        state = self._channels[event.channel]
        if state["connected"]:
            state["slide"] = self._page(event.channel, event.slide)
        # The event describes its source observation; conditions use the latest
        # actual snapshot, which may be newer than a queued observation.
        self._refresh()
        if (self._paused or not state["connected"] or not state["send"]
                or received_epochs[event.channel] != self._epochs[event.channel]):
            self._ignore(event, "paused_or_sending_disabled")
            return
        if event.origin not in ("external", "linked"):
            self._ignore(event, "unknown_origin")
            return
        if event.type not in ("slideEntered", "shapeTriggered") or self._page(event.channel, event.slide) is None:
            self._ignore(event, "unsupported_or_unbound_event")
            return
        if event.type == "shapeTriggered":
            shapes = self.show["channels"][event.channel]["slides"][event.slide].get("shapes", {})
            if event.shape not in shapes:
                self._ignore(event, "unbound_shape")
                return
        if event.origin == "external":
            chain_id = uuid4().hex
            chain = _Chain(received_epochs)
            self._chains[chain_id] = chain
            while len(self._chains) > self.MAX_RETAINED_CHAINS:
                self._chains.popitem(last=False)
        else:
            chain_id = event.chain_id
            chain = self._chains.get(chain_id)
            if chain is None or chain.halted or chain.epochs[event.channel] != self._epochs[event.channel]:
                self._ignore(event, "expired_or_unknown_chain")
                return
            self._chains.move_to_end(chain_id)
        snapshot = {key: value["slide"] for key, value in self._channels.items()}
        candidates = []
        for index, rule in enumerate(self.show["rules"]):
            if not rule.get("enabled", True) or index in chain.rules:
                continue
            if event.origin == "linked" and not rule.get("acceptLinkedEvents", False):
                continue
            when = rule["when"]
            if (when["type"], when["channel"], when["slide"]) != (event.type, event.channel, event.slide):
                continue
            if event.type == "shapeTriggered" and when["shape"] != event.shape:
                continue
            if not all(snapshot.get(item["channel"]) == item["slide"] for item in rule.get("conditions", [])):
                continue
            candidates.append((index, rule))
        candidates.sort(key=lambda item: (-item[1].get("priority", 0), item[0]))
        winners = set()
        plan = []
        for index, rule in candidates:
            groups = OrderedDict()
            for action_index, action in enumerate(rule["actions"]):
                groups.setdefault(action["channel"], []).append((action_index, action))
            for target, actions in groups.items():
                if target not in winners:
                    winners.add(target)
                    plan.append((index, target, actions))
                    chain.rules.add(index)
                else:
                    self._emit("target_suppressed", chain_id=chain_id, rule_index=index, channel=target)
        self._emit("event", event_id=event.event_id, chain_id=chain_id, origin=event.origin,
                   channel=event.channel, slide=event.slide, event_type=event.type)
        for rule_index, target, actions in plan:
            self._dispatch(chain_id, chain, rule_index, target, actions)

    def _dispatch(self, chain_id, chain, rule_index, target, actions):
        for action_index, action in actions:
            if self._paused or self._chains.get(chain_id) is not chain or chain.halted:
                return
            self._refresh()
            if self._paused or self._chains.get(chain_id) is not chain or chain.halted:
                return
            state = self._channels[target]
            if (not state["connected"] or not state["receive"]
                    or chain.epochs[target] != self._epochs[target]):
                self._emit("action_skipped", chain_id=chain_id, rule_index=rule_index,
                           channel=target, reason="receiving_disabled_or_session_changed")
                return
            if action["type"] == "gotoClick" and state["slide"] != action["slide"]:
                self._emit("action_skipped", chain_id=chain_id, rule_index=rule_index,
                           channel=target, reason="gotoClick_page_precondition", status="failed")
                return
            if (action["type"] == "gotoSlide" and state["slide"] == action["slide"]
                    and not action.get("resetAnimations", True)):
                self._emit("action_skipped", chain_id=chain_id, rule_index=rule_index,
                           channel=target, reason="already_at_page_without_reset")
                continue
            if chain.attempts >= MAX_ACTIONS_PER_CHAIN:
                chain.halted = True
                return
            chain.attempts += 1
            try:
                result = self.adapter.execute(copy.deepcopy(action), chain_id)
                if not isinstance(result, ActionResult) or result.status not in ("observed", "failed", "unknown"):
                    result = ActionResult("unknown", "Invalid adapter result")
            except PlaybackError as exc:
                result = ActionResult("failed", str(exc))
            except Exception as exc:
                result = ActionResult("unknown", str(exc))
            self._refresh()
            self._emit("action_result", chain_id=chain_id, rule_index=rule_index,
                       action_index=action_index, channel=target, action=action,
                       status=result.status, message=result.message, attempts=chain.attempts)
            for event in result.events:
                if event.origin == "linked" and event.chain_id != chain_id:
                    self._ignore(event, "mismatched_command_chain")
                    continue
                if result.status != "observed" and event.origin == "linked":
                    event = replace(event, origin="unknown")
                self._enqueue(event)
            if chain.attempts == MAX_ACTIONS_PER_CHAIN:
                chain.halted = True
                self._emit("chain_limit", chain_id=chain_id, attempts=chain.attempts,
                           rule_index=rule_index, channel=target)
            if result.status != "observed":
                return
