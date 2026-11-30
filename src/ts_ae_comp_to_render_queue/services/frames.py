"""
Frames on disk: progress for image sequence renders.

RenderQueueItem.elapsedSeconds stays 0 while an item renders, so progress for image sequences
comes from the files: the frames written since the render started (new files, or files whose
modification time changed, compared with a listing taken before the render). Listing a folder on
a slow share can take a while, so callers run these off the GUI thread.
"""
import os
import re

SEQUENCE_TOKEN = re.compile(r"\[(#+)\]")


def sequence_pattern(path):
    """
    (folder, compiled regex) for an image sequence output path such as
    "C:/renders/shot_[####].exr", or None for a single-file (movie) output.
    """
    if not path:
        return None
    folder, name = os.path.split(path)
    match = SEQUENCE_TOKEN.search(name)
    if not match:
        return None
    pattern = re.compile("^%s\\d{%d,}%s$" % (
        re.escape(name[:match.start()]), len(match.group(1)), re.escape(name[match.end():])), re.IGNORECASE)
    return folder, pattern


def list_sequence(path):
    """
    {file name: modification time} for the frames of a sequence output path on disk.
    Empty when the folder doesn't exist yet; None for a movie path.
    """
    parsed = sequence_pattern(path)
    if parsed is None:
        return None
    folder, pattern = parsed
    frames = {}
    try:
        for entry in os.scandir(folder):
            if pattern.match(entry.name):
                try:
                    frames[entry.name] = entry.stat().st_mtime
                except OSError:
                    pass
    except OSError:
        pass
    return frames


def count_written_frames(path, baseline):
    """
    Frames of a sequence written since `baseline` (a list_sequence() result) was taken: new files,
    and existing files whose modification time changed (re-rendering over an existing version).
    Compares file server times with file server times, so clock differences between this machine
    and the server don't matter.
    """
    current = list_sequence(path)
    if current is None:
        return None
    baseline = baseline or {}
    return sum(1 for name, mtime in current.items() if baseline.get(name) != mtime)


def format_seconds(seconds):
    seconds = int(round(seconds))
    if seconds < 60:
        return "%ds" % seconds
    minutes, seconds = divmod(seconds, 60)
    if minutes < 60:
        return "%dm %02ds" % (minutes, seconds)
    hours, minutes = divmod(minutes, 60)
    return "%dh %02dm" % (hours, minutes)
