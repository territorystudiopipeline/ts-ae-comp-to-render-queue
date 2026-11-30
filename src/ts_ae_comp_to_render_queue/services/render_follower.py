"""
Follows a local After Effects render through the host's render_status() polls.

No Qt: the window calls ``poll()`` from its timer (about once a second) and runs the frame counts
the follower asks for on a worker thread (services/frames.py), handing results back with
``set_frames()``. Every call returns the row updates to show, as ``Change`` tuples.

States per item: waiting -> rendering -> done / stopped / failed, or not_rendered when the render
ended (or the item left the queue) before reaching it.
"""
import collections
import time

from ..host import base
from . import frames as frames_mod

WAITING = "waiting"            # queued, the render hasn't reached it yet
RENDERING = "rendering"
DONE = "done"
STOPPED = "stopped"            # stopped by the user
FAILED = "failed"              # stopped by an error
NOT_RENDERED = "not_rendered"  # still queued when the render ended
FINAL_STATES = (DONE, STOPPED, FAILED, NOT_RENDERED)

STATUS_STATES = {
    base.QUEUED: WAITING,
    base.RENDERING: RENDERING,
    base.DONE: DONE,
    base.USER_STOPPED: STOPPED,
    base.ERR_STOPPED: FAILED,
    base.WILL_CONTINUE: DONE,
}

Change = collections.namedtuple("Change", "key state message")


def find_status(items, locator):
    """The render_status() entry for a locator (same rules as the hosts), or None."""
    index = locator.get("index")
    for entry in items:
        if entry["index"] == index and entry["compId"] == locator["compId"]:
            return entry
    matches = [entry for entry in items if entry["compId"] == locator["compId"]]
    return matches[0] if len(matches) == 1 else None


class RenderFollower(object):
    """
    Usage::

        follower = RenderFollower(entries)
        changes = follower.start()              # everything waiting
        host.start_render()                     # unless following a render already running
        ... every second: changes = follower.poll(host.render_status())
        ... until follower.finished; then follower.summary

    :param entries: one dict per render queue item to follow:
        ``{"key": row key, "item": locator, "outputs": [output paths], "expected": frames or None}``
    :param count_frames: report image sequence outputs in ``count_requests``. Needs a baseline
        listing before the render starts, so it's off when following a render already running.
    """

    IDLE_POLLS_TO_FINISH = 2  # After Effects can report rendering=False for a moment between items

    def __init__(self, entries, count_frames=True, clock=time.time):
        self.clock = clock
        self.entries = []
        for entry in entries:
            entry = dict(entry)
            outputs = entry.get("outputs") or []
            entry["sequence"] = ([p for p in outputs if frames_mod.sequence_pattern(p)]
                                 if count_frames else [])
            entry.update(state=None, started=None, seconds=None, frames=None)
            self.entries.append(entry)
        self._by_key = dict((entry["key"], entry) for entry in self.entries)
        self._idle_polls = 0
        self._started_at = None
        self.finished = False
        self.summary = None
        self.count_requests = []  # (key, [sequence paths]) to count after this poll

    # ------------------------------------------------------------------ control

    def sequence_outputs(self):
        """{key: [sequence output paths]}: what to list for baselines before the render starts."""
        return dict((e["key"], list(e["sequence"])) for e in self.entries if e["sequence"])

    def start(self):
        self._started_at = self.clock()
        return [self._set_state(entry, WAITING) for entry in self.entries]

    def poll(self, status):
        """Apply one render_status() result. Returns the changes to show."""
        changes = []
        self.count_requests = []
        if self.finished:
            return changes
        any_rendering = bool(status.get("rendering"))
        items = status.get("items") or []
        for entry in self.entries:
            if entry["state"] in FINAL_STATES:
                continue
            found = find_status(items, entry["item"])
            state = STATUS_STATES.get(found["status"]) if found else None
            if state is None:  # e.g. unqueued while rendering, or removed
                state = NOT_RENDERED
            if state == RENDERING:
                any_rendering = True
                self._request_count(entry)
            if state != entry["state"]:
                changes.append(self._set_state(entry, state))

        if any_rendering:
            self._idle_polls = 0
            return changes
        self._idle_polls += 1
        if self._idle_polls >= self.IDLE_POLLS_TO_FINISH:
            changes += self.finish()
        return changes

    def finish(self, error=None):
        """End following: anything not finished becomes not rendered. Returns the changes."""
        changes = []
        for entry in self.entries:
            if entry["state"] in (WAITING, RENDERING, None):
                changes.append(self._set_state(entry, NOT_RENDERED))
        counts = {}
        for entry in self.entries:
            counts[entry["state"]] = counts.get(entry["state"], 0) + 1
        self.summary = {"counts": counts, "error": error,
                        "seconds": self.clock() - (self._started_at or self.clock())}
        self.finished = True
        return changes

    def set_frames(self, key, frames):
        """A frame count arrived for ``key``. Returns the change to show, or None."""
        entry = self._by_key.get(key)
        if entry is None:
            return None
        entry["frames"] = frames
        if entry["state"] in (RENDERING, DONE, STOPPED, FAILED):
            return Change(key, entry["state"], self.describe(entry))
        return None

    # ------------------------------------------------------------------ helpers

    def _request_count(self, entry):
        if entry["sequence"]:
            self.count_requests.append((entry["key"], list(entry["sequence"])))

    def _set_state(self, entry, state):
        previous = entry["state"]
        entry["state"] = state
        now = self.clock()
        if state == RENDERING:
            entry["started"] = now
        elif previous == RENDERING and entry["started"] is not None:
            entry["seconds"] = now - entry["started"]
        if state in (DONE, STOPPED, FAILED):
            self._request_count(entry)  # final frame count
        return Change(entry["key"], state, self.describe(entry))

    @staticmethod
    def _frames_text(entry):
        if entry["frames"] is None:
            return ""
        if entry.get("expected"):
            return "%d/%d frames" % (min(entry["frames"], entry["expected"]), entry["expected"])
        return "%d frames" % entry["frames"]

    def describe(self, entry):
        """Short text for an entry's status cell."""
        state = entry["state"]
        if state == RENDERING:
            return self._frames_text(entry) or "Started"
        if state in (DONE, STOPPED, FAILED):
            parts = []
            if entry["seconds"] is not None:
                parts.append(frames_mod.format_seconds(entry["seconds"]))
            frames = self._frames_text(entry)
            if frames:
                parts.append(frames)
            return "  ·  ".join(parts)
        if state == NOT_RENDERED:
            return "Not rendered"
        return ""
