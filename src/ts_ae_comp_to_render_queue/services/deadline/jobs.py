"""
Deadline jobs of submitted render queue items: the comment tag that links an item to its job, job
states, and the Deadline Web Service requests. No Qt (monitor.py polls these on a thread).

The link lives in the render queue item's Comment (shown in After Effects' Render Queue panel,
saved with the project), as a tag such as "[Deadline 6a3f19c0d1e2f3a4b5c6d7e8 queued]". Other
comment text is kept. After Effects can't mark an item Done from a script, so a submitted item
is unqueued and the tag records the job and its last known state.
"""
import re

# Job states (also written in the comment tag)
QUEUED = "queued"
RENDERING = "rendering"
SUSPENDED = "suspended"
COMPLETED = "completed"
FAILED = "failed"
NOT_FOUND = "missing"
UNKNOWN = "unknown"
STATES = (QUEUED, RENDERING, SUSPENDED, COMPLETED, FAILED, NOT_FOUND, UNKNOWN)

TAG_RE = re.compile(r"\s*\[Deadline ([0-9A-Za-z]+)(?: ([a-z]+))?\]")


# ---------------------------------------------------------------------------------- comment tag

def read_tag(comment):
    """
        The Deadline link in a render queue item comment.

        Returns:
            tuple: (job_id, state), or None when the comment has no tag.
    """
    match = TAG_RE.search(comment or "")
    if not match:
        return None
    state = match.group(2) if match.group(2) in STATES else UNKNOWN
    return match.group(1), state


def write_tag(comment, job_id, state):
    """
        The comment with its Deadline tag set (added at the end, or replaced in place).
    """
    tag = "[Deadline %s %s]" % (job_id, state)
    comment = comment or ""
    if TAG_RE.search(comment):
        return TAG_RE.sub(lambda m: (" " if m.start() else "") + tag, comment, count=1)
    return ("%s %s" % (comment.rstrip(), tag)).strip()


def clear_tag(comment):
    """The comment without its Deadline tag."""
    return TAG_RE.sub("", comment or "").strip()


# ---------------------------------------------------------------------------------- job status

# Deadline job "Stat" values
_STAT = {0: UNKNOWN, 1: QUEUED, 2: SUSPENDED, 3: COMPLETED, 4: FAILED, 6: QUEUED}


def job_info(job):
    """
        Summarise a Deadline job (a DeadlineConnect job dict).

        Returns:
            dict: {"state", "done", "total", "failed_tasks", "name"}
    """
    def number(key):
        try:
            return int(job.get(key) or 0)
        except (TypeError, ValueError):
            return 0

    props = job.get("Props") or {}
    state = _STAT.get(number("Stat"), UNKNOWN)
    done = number("CompletedChunks")
    total = 0
    try:
        total = int(props.get("Tasks") or 0)
    except (TypeError, ValueError):
        pass
    if not total:
        total = sum(number(key) for key in ("CompletedChunks", "QueuedChunks", "RenderingChunks", "FailedChunks",
                                            "PendingChunks", "SuspendedChunks"))
    if state == QUEUED and number("RenderingChunks"):
        state = RENDERING
    elif state == QUEUED and done:
        state = RENDERING  # between tasks: some done, more to go
    return {"state": state, "done": done, "total": total, "failed_tasks": number("FailedChunks"),
            "name": props.get("Name") or ""}


def fetch_jobs(connection, job_ids):
    """
        Ask the Deadline Web Service about some jobs. Safe in any thread.

        Args:
            connection (dict): from connection.connection_settings() (host, port, TLS).

        Returns:
            dict: {job_id: job_info(...)}; jobs Deadline doesn't know are NOT_FOUND.

        Raises:
            Exception: If Deadline can't be reached.
    """
    from .connection import connect, describe

    deadline = connect(connection)
    job_ids = list(job_ids)
    jobs = deadline.Jobs.GetJobs(job_ids)
    if not isinstance(jobs, list):
        # DeadlineConnect returns the error text as a string
        raise Exception("%s: %s" % (describe(connection), jobs))
    result = {}
    for job in jobs:
        if isinstance(job, dict) and job.get("_id") in job_ids:
            result[job["_id"]] = job_info(job)
    for job_id in job_ids:
        result.setdefault(job_id, {"state": NOT_FOUND, "done": 0, "total": 0, "failed_tasks": 0, "name": ""})
    return result
