"""Plain data exchanged between the scheduler and playback adapters."""

from dataclasses import dataclass, field
from typing import List, Optional
from uuid import uuid4


@dataclass
class Event:
    type: str
    channel: str
    slide: str
    shape: Optional[str] = None
    origin: str = "external"
    chain_id: Optional[str] = None
    event_id: str = field(default_factory=lambda: uuid4().hex)


@dataclass
class ActionResult:
    status: str
    message: str = ""
    events: List[Event] = field(default_factory=list)


class PlaybackError(RuntimeError):
    """A playback precondition or native capability is unavailable."""
