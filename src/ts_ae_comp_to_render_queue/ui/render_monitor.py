"""
Follows a local After Effects render in the window: a Qt timer around services/render_follower.

Every POLL_MS the monitor asks the host for render_status() (one short script run) and passes it
to the follower, which says which rows changed. Image sequence progress comes from counting the
frames on disk, on a worker thread, so a slow share never holds up the window. Movies have no
frames to count and only show Rendering, then Done.
"""
import logging

from qtpy import QtCore

from ..host import base
from ..services import frames
from ..services import render_follower as rf

logger = logging.getLogger(__name__)

# Re-exported for the window
WAITING, RENDERING, DONE, STOPPED, FAILED, NOT_RENDERED = (
    rf.WAITING, rf.RENDERING, rf.DONE, rf.STOPPED, rf.FAILED, rf.NOT_RENDERED)
format_seconds = frames.format_seconds


class FrameCountWorker(QtCore.QObject):
    """Lists output folders on a worker thread. Only talks to the GUI through queued signals."""

    counted = QtCore.Signal(object, int)  # key, frames written

    def __init__(self):
        super(FrameCountWorker, self).__init__()
        self._baselines = {}

    @QtCore.Slot(object, object)
    def take_baseline(self, key, paths):
        for path in paths:
            listing = frames.list_sequence(path)
            if listing is not None:
                self._baselines[(key, path)] = listing

    @QtCore.Slot(object, object)
    def count(self, key, paths):
        total = None
        for path in paths:
            written = frames.count_written_frames(path, self._baselines.get((key, path)))
            if written is not None:
                total = max(total or 0, written)  # several sequence outputs write the same frames
        if total is not None:
            self.counted.emit(key, total)


class LocalRenderMonitor(QtCore.QObject):
    """
    Usage::

        monitor = LocalRenderMonitor(host, RenderFollower(entries), parent=window)
        monitor.item_changed.connect(...)
        monitor.take_baselines()     # before the render starts (skip when following a running one)
        host.start_render()
        monitor.start()
    """

    item_changed = QtCore.Signal(object, str, str)   # key, state, message
    finished = QtCore.Signal(object)                 # summary dict

    POLL_MS = 1000

    _baseline_requested = QtCore.Signal(object, object)
    _count_requested = QtCore.Signal(object, object)

    def __init__(self, host, follower, parent=None):
        super(LocalRenderMonitor, self).__init__(parent)
        self.host = host
        self.follower = follower
        self._outputs = dict((e["key"], e.get("outputs") or []) for e in follower.entries)
        self._timer = QtCore.QTimer(self)
        self._timer.setSingleShot(True)
        self._timer.timeout.connect(self._poll)
        self._in_poll = False
        self.active = False
        self._thread = None
        self._worker = None

    def outputs(self, key):
        return self._outputs.get(key, [])

    def take_baselines(self):
        """List the existing frames now, before the render writes any."""
        self._start_frame_counting()

    def start(self):
        self.active = True
        self._start_frame_counting()
        self._emit(self.follower.start())
        self._timer.start(0)

    def stop(self):
        """Stop following (the render itself carries on in After Effects)."""
        self.active = False
        self._timer.stop()
        self._stop_frame_counting()

    def is_running(self):
        return self.active

    def _emit(self, changes):
        for change in changes:
            if change is not None:
                self.item_changed.emit(change.key, change.state, change.message)

    def _poll(self):
        if not self.active or self._in_poll:
            return
        self._in_poll = True
        try:
            try:
                changes = self.follower.poll(self.host.render_status())
            except base.HostError as error:
                logger.warning("Lost track of the render: %s", error)
                changes = self.follower.finish(error=str(error))
            self._emit(changes)
            for key, paths in self.follower.count_requests:
                if self._thread is not None:
                    self._count_requested.emit(key, paths)
        finally:
            self._in_poll = False
        if self.follower.finished:
            self._finish()
        elif self.active:
            self._timer.start(self.POLL_MS)

    def _finish(self):
        self.active = False
        self._timer.stop()
        # Let the final frame counts arrive before the thread goes away
        QtCore.QTimer.singleShot(1500, self._stop_frame_counting)
        self.finished.emit(self.follower.summary)

    def _on_counted(self, key, count):
        self._emit([self.follower.set_frames(key, count)])

    def _start_frame_counting(self):
        sequences = self.follower.sequence_outputs()
        if self._thread is not None or not sequences:
            return
        self._thread = QtCore.QThread(self)
        self._worker = FrameCountWorker()
        self._worker.moveToThread(self._thread)
        self._baseline_requested.connect(self._worker.take_baseline, QtCore.Qt.QueuedConnection)
        self._count_requested.connect(self._worker.count, QtCore.Qt.QueuedConnection)
        self._worker.counted.connect(self._on_counted, QtCore.Qt.QueuedConnection)
        self._thread.finished.connect(self._worker.deleteLater)
        self._thread.start()
        for key, paths in sequences.items():
            self._baseline_requested.emit(key, paths)

    def _stop_frame_counting(self, wait_ms=3000):
        thread = self._thread
        if thread is None:
            return
        self._thread = None
        try:
            thread.quit()
            if not thread.wait(wait_ms):
                logger.warning("Frame counting is still listing a folder; leaving it to finish")
        except RuntimeError:
            pass
