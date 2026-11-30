"""
Frame ranges: the row's frame range mode and text, as frame numbers and as After Effects time spans.

Frame numbers are the comp's display frames (what After Effects writes into ``[####]``). All ranges
are inclusive: "1025 - 1074" renders 50 frames, and the time span sent to After Effects, the text
shown in the row and the Deadline frame list all agree.
"""
import re

WORK_AREA = "work_area"
COMP = "comp"
SINGLE = "single"
CUSTOM = "custom"
MODES = (WORK_AREA, COMP, SINGLE, CUSTOM)
LABELS = {
    WORK_AREA: "Work area frame range",
    COMP: "Comp frame range",
    SINGLE: "Single frame",
    CUSTOM: "Custom frame range",
}
EDITABLE = (SINGLE, CUSTOM)  # the row's frame text is only typed in for these


class FrameRangeError(ValueError):
    """The frame range can't be used (bad text, outside the comp)."""


def frame_count(seconds, comp):
    return int(round(seconds / comp["frameDuration"]))


def comp_frames(comp):
    first = comp["displayStartFrame"]
    return first, first + frame_count(comp["duration"], comp) - 1


def work_area_frames(comp):
    first = comp["displayStartFrame"] + frame_count(comp["workAreaStart"], comp)
    return first, first + frame_count(comp["workAreaDuration"], comp) - 1


def item_frames(item):
    """The frames a render queue item renders, from its time span (snapshot item)."""
    comp = item["comp"]
    first = comp["displayStartFrame"] + frame_count(item["timeSpanStart"], comp)
    return first, first + frame_count(item["timeSpanDuration"], comp) - 1


def format_range(first, last):
    return "%d - %d" % (first, last)


def default_text(mode, comp, default_first=1001, default_last=1100):
    """The text a row shows when its mode is picked."""
    if mode == WORK_AREA:
        return format_range(*work_area_frames(comp))
    if mode == COMP:
        return format_range(*comp_frames(comp))
    if mode == SINGLE:
        return str(default_first)
    if mode == CUSTOM:
        return format_range(default_first, default_last)
    raise FrameRangeError("Unknown frame range mode: %s" % mode)


def parse(mode, text, comp):
    """
    (first, last) frames for a row.

    :raises FrameRangeError: when the text can't be read, the range is backwards, or it falls
        outside the comp (After Effects can't render frames the comp doesn't have).
    """
    if mode == WORK_AREA:
        return work_area_frames(comp)
    if mode == COMP:
        return comp_frames(comp)
    text = (text or "").strip()
    if mode == SINGLE:
        match = re.match(r"^(\d+)$", text)
        if not match:
            raise FrameRangeError("Enter one frame number, e.g. 1001 (got '%s')" % text)
        first = last = int(match.group(1))
    elif mode == CUSTOM:
        match = re.match(r"^(\d+)\D+(\d+)$", text)
        if not match:
            raise FrameRangeError("Enter a range like 1001 - 1100 (got '%s')" % text)
        first, last = int(match.group(1)), int(match.group(2))
        if last < first:
            raise FrameRangeError("The range %s ends before it starts" % text)
    else:
        raise FrameRangeError("Unknown frame range mode: %s" % mode)
    comp_first, comp_last = comp_frames(comp)
    if first < comp_first or last > comp_last:
        raise FrameRangeError("Frames %s are outside the comp (%s)"
                              % (format_range(first, last), format_range(comp_first, comp_last)))
    return first, last


def time_span_request(mode, text, comp):
    """The set_time_span operation fields for a row (host/base.py OP_SET_TIME_SPAN)."""
    first, last = parse(mode, text, comp)  # validates single/custom too
    if mode == WORK_AREA:
        return {"mode": "work_area"}
    if mode == COMP:
        return {"mode": "comp"}
    frame_duration = comp["frameDuration"]
    return {"mode": "custom",
            "start": (first - comp["displayStartFrame"]) * frame_duration,
            "duration": (last - first + 1) * frame_duration}
