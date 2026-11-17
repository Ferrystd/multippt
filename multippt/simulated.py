"""An in-memory playback adapter for rehearsal, without opening Office."""

import copy

from .models import ActionResult, Event, PlaybackError


class SimulatedAdapter:
    def __init__(self, show):
        self.show = copy.deepcopy(show)
        self.actions = []
        self._started = False
        self._pages = {channel: None for channel in self.show["channels"]}

    def start(self):
        if not self._started:
            self._pages = {channel: next(iter(spec["slides"]))
                           for channel, spec in self.show["channels"].items()}
            self._started = True
        return self.snapshot()

    def snapshot(self):
        return dict(self._pages)

    def health(self):
        return {channel: self._started for channel in self._pages}

    def _check(self, channel, slide):
        if not self._started:
            raise PlaybackError("The simulated adapter is not started")
        if channel not in self._pages:
            raise PlaybackError("Unknown channel: {}".format(channel))
        if slide not in self.show["channels"][channel]["slides"]:
            raise PlaybackError("Unknown slide alias: {}".format(slide))

    def navigate(self, channel, slide):
        self._check(channel, slide)
        if self._pages[channel] == slide:
            return []
        self._pages[channel] = slide
        return [Event("slideEntered", channel, slide)]

    def trigger(self, channel, slide, shape):
        self._check(channel, slide)
        if self._pages[channel] != slide:
            raise PlaybackError("Navigate to the trigger's slide first")
        if shape not in self.show["channels"][channel]["slides"][slide].get("shapes", {}):
            raise PlaybackError("Unknown shape alias: {}".format(shape))
        return [Event("shapeTriggered", channel, slide, shape=shape)]

    def execute(self, action, chain_id):
        try:
            channel, slide = action["channel"], action["slide"]
            self._check(channel, slide)
            if action["type"] == "gotoSlide":
                changed = self._pages[channel] != slide
                self._pages[channel] = slide
                events = [Event("slideEntered", channel, slide, origin="linked", chain_id=chain_id)] if changed else []
                result = ActionResult("observed", "Simulated slide state observed", events)
            elif action["type"] == "gotoClick":
                if self._pages[channel] != slide:
                    raise PlaybackError("gotoClick requires the specified slide to be current")
                result = ActionResult("observed", "Simulated click step recorded; no native animation played")
            else:
                raise PlaybackError("Unsupported simulated action: {}".format(action["type"]))
        except PlaybackError as exc:
            result = ActionResult("failed", str(exc))
        self.actions.append({"action": copy.deepcopy(action), "chain_id": chain_id, "status": result.status})
        return result

    def poll(self):
        # navigate/trigger/execute return their events directly, exactly once.
        return []

    def close(self):
        self._started = False
        self._pages = {channel: None for channel in self._pages}
