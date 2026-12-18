# Copyright (c) 2026 Territory Studio
"""
Links render queue items to their Deadline jobs and follows those jobs.

The link lives in the render queue item's Comment (shown in After Effects' Render Queue panel,
saved with the project), as a tag such as "[Deadline 6a3f19c0d1e2f3a4b5c6d7e8 queued]". Other
comment text is kept. After Effects can't mark an item Done from a script, so a submitted item
is unqueued and the tag records the job and its last known state; the table builds farm rows
from it whenever the window opens.

DeadlineJobMonitor asks the Deadline Web Service (DeadlineConnect) about all followed jobs in
one request, on a worker thread, every POLL_MS while the window is open.
"""
import logging

from qtpy import QtCore

logger = logging.getLogger(__name__)

# The pure parts live in services/deadline/jobs.py (no Qt); re-exported for the window.
from ..services.deadline.jobs import (COMPLETED, FAILED, NOT_FOUND, QUEUED, RENDERING, STATES, SUSPENDED,  # noqa: E402,F401
                   TAG_RE, UNKNOWN, clear_tag, fetch_jobs, job_info, read_tag, write_tag)


class _FetchWorker(QtCore.QObject):
    """Runs fetch_jobs on the monitor's thread; talks to the GUI only through signals."""
    fetched = QtCore.Signal(object, str)  # {job_id: info}, error text

    def __init__(self, connection):
        super(_FetchWorker, self).__init__()
        self.connection = connection

    @QtCore.Slot(object)
    def fetch(self, job_ids):
        try:
            self.fetched.emit(fetch_jobs(self.connection, job_ids), "")
        except Exception as e:
            self.fetched.emit({}, str(e) or e.__class__.__name__)


# Threads still finishing a request when their monitor was stopped (a QThread destroyed while
# running aborts the process, and a Web Service request can't be interrupted)
_FINISHING = set()


class DeadlineJobMonitor(QtCore.QObject):
    """
        Follow Deadline jobs while the window is open.

        Usage:
            monitor = DeadlineJobMonitor(connection, parent=dialog)
            monitor.job_updated.connect(...)
            monitor.set_jobs(["6a3f..."])   # starts polling

        Signals:
            job_updated (str, dict): A job's latest info (see job_info), emitted on every poll.
            error (str): Deadline couldn't be reached (polling carries on).
    """
    job_updated = QtCore.Signal(str, object)
    error = QtCore.Signal(str)

    POLL_MS = 20000
    # Jobs in these states are no longer polled
    FINAL_STATES = (COMPLETED, NOT_FOUND)

    _fetch_requested = QtCore.Signal(object)

    def __init__(self, connection, parent=None):
        """connection: from services.deadline.connection.connection_settings()."""
        super(DeadlineJobMonitor, self).__init__(parent)
        self.connection = connection
        self._jobs = set()
        self._in_flight = False
        self._timer = QtCore.QTimer(self)
        self._timer.setSingleShot(True)
        self._timer.timeout.connect(self.poll_now)
        self._thread = None
        self._worker = None

    def set_jobs(self, job_ids):
        """Follow these jobs (replaces the list). Polls straight away when it changes."""
        job_ids = set(job_ids)
        added = job_ids - self._jobs
        self._jobs = job_ids
        if not self._jobs:
            self._timer.stop()
        elif added:
            self.poll_now()

    def add_job(self, job_id):
        self.set_jobs(self._jobs | {job_id})

    def jobs(self):
        return set(self._jobs)

    def poll_now(self):
        if not self._jobs:
            return
        if self._in_flight:
            return  # the reply schedules the next poll
        self._start_thread()
        self._in_flight = True
        self._fetch_requested.emit(sorted(self._jobs))

    def stop(self):
        """Stop polling. A request already sent finishes on its own."""
        self._jobs = set()
        self._timer.stop()
        thread, self._thread = self._thread, None
        if thread is None:
            return
        try:
            self._fetch_requested.disconnect()
        except (RuntimeError, TypeError):
            pass
        thread.quit()
        if not thread.wait(2000):
            # Still waiting on Deadline: keep the thread alive until it ends by itself
            thread.setParent(None)
            _FINISHING.add(thread)
            thread.finished.connect(lambda t=thread: _FINISHING.discard(t))
            logger.debug("Deadline status request still running; leaving it to finish")

    # ------------------------------------------------------------------ internals

    def _start_thread(self):
        if self._thread is not None:
            return
        self._thread = QtCore.QThread()
        self._worker = _FetchWorker(self.connection)
        self._worker.moveToThread(self._thread)
        self._fetch_requested.connect(self._worker.fetch, QtCore.Qt.QueuedConnection)
        self._worker.fetched.connect(self._on_fetched, QtCore.Qt.QueuedConnection)
        self._thread.finished.connect(self._worker.deleteLater)
        self._thread.start()

    def _on_fetched(self, results, error):
        self._in_flight = False
        if self._thread is None:
            return  # stopped meanwhile
        if error:
            logger.debug("Deadline status check failed: %s" % error)
            self.error.emit(error)
        for job_id, info in results.items():
            if job_id not in self._jobs:
                continue
            if info["state"] in self.FINAL_STATES:
                self._jobs.discard(job_id)
            self.job_updated.emit(job_id, info)
        if self._jobs:
            self._timer.start(self.POLL_MS)
