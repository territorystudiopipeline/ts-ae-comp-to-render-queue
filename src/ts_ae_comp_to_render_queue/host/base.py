"""
The host contract: the only code that talks to After Effects.

Services and the window never hold After Effects objects. They exchange plain data with a
RenderQueueHost and address render queue items by locator.

``snapshot()``
    The project and its render queue (see SNAPSHOT FORMAT). One call.

``render_status()``
    Cheap poll while rendering: ``{"rendering": bool, "items": [{"index", "compId", "status"}]}``.

``execute(ops, label)``
    Runs a batch of operations (OP_* below) as one undo group, with After Effects dialogs
    suppressed. Every item is re-resolved from its locator just before it's changed. A failure
    never stops the batch. Returns one result per op, in order:
    ``{"id", "status": "ok" | "failed", "message", "value"}``.

``save()``, ``start_render(show_window=True)``, ``open_comp(comp_id)``
    Save the project; start renderQueue.renderAsync(); open a comp in the viewer.

LOCATOR::

    {"index": 1-based queue index, "compId": the item's comp id}

    The item at ``index`` is used when its comp matches. Otherwise the only item with that comp
    is used. Several items with the comp and none at the index is an error ("ambiguous").

SNAPSHOT FORMAT::

    {"project": {"name", "path", "displayStartFrame", "hostVersion"},   # path None if unsaved
     "rendering": bool,
     "selectedCompIds": [id, ...],
     "templates": [output module template names],    # empty when the queue is empty
     "items": [{"index", "compId", "status", "render", "comment",
                "timeSpanSetting",                     # TIME_SPAN_* (None if unreadable)
                "timeSpanStart", "timeSpanDuration",   # seconds, comp time
                "outputModules": [{"index", "name", "path"}],      # path None if not set
                "comp": {"id", "name", "frameRate", "frameDuration", "duration",
                         "displayStartFrame", "displayStartTime",
                         "workAreaStart", "workAreaDuration", "width", "height"}}]}

Times are in seconds, as After Effects stores them; frame numbers are worked out by services.
"""


class HostError(RuntimeError):
    """After Effects could not be reached, or a request failed as a whole."""


# Render queue item statuses (RQItemStatus names)
QUEUED = "QUEUED"
UNQUEUED = "UNQUEUED"
NEEDS_OUTPUT = "NEEDS_OUTPUT"
RENDERING = "RENDERING"
DONE = "DONE"
USER_STOPPED = "USER_STOPPED"
ERR_STOPPED = "ERR_STOPPED"
WILL_CONTINUE = "WILL_CONTINUE"
UNKNOWN = "UNKNOWN"
EDITABLE_STATUSES = (QUEUED, NEEDS_OUTPUT, UNQUEUED)

# The render settings "Time Span" value
TIME_SPAN_COMP = 0
TIME_SPAN_WORK_AREA = 1
TIME_SPAN_CUSTOM = 2

# Operations understood by every host
OP_ADD_COMP = "add_comp"                # {"compId"} -> value {"index"}
OP_SET_RENDER = "set_render"            # {"item", "render": bool}
OP_ENSURE_TEMPLATE = "ensure_template"  # {"templateName", "presetPath"}: import the preset if missing
OP_APPLY_TEMPLATE = "apply_template"    # {"item", "templateName", "module": 1}
OP_SET_TIME_SPAN = "set_time_span"      # {"item", "mode": comp|work_area|custom, "start", "duration"}
OP_SET_OUTPUT = "set_output"            # {"item", "path", "module": n or "last"}
OP_SET_COMMENT = "set_comment"          # {"item", "comment"}
OP_DUPLICATE = "duplicate"              # {"item", "queue": bool} -> value {"index"}
OP_REMOVE = "remove"                    # {"item"}

ALL_OPS = (OP_ADD_COMP, OP_SET_RENDER, OP_ENSURE_TEMPLATE, OP_APPLY_TEMPLATE, OP_SET_TIME_SPAN,
           OP_SET_OUTPUT, OP_SET_COMMENT, OP_DUPLICATE, OP_REMOVE)

TIME_SPAN_MODES = ("comp", "work_area", "custom")

OK = "ok"
FAILED = "failed"


def locator(item):
    """The locator of a snapshot item."""
    return {"index": item["index"], "compId": item["compId"]}


def find_item(items, locator):
    """
    The snapshot or render_status item for a locator, by the same rules the hosts use: the item at
    the index when its comp matches, otherwise the only item with that comp. None if not found.
    """
    if not locator:
        return None
    for item in items:
        if item["index"] == locator.get("index") and item["compId"] == locator.get("compId"):
            return item
    matches = [item for item in items if item["compId"] == locator.get("compId")]
    return matches[0] if len(matches) == 1 else None


def op(kind, op_id=None, **fields):
    """One operation for ``execute``."""
    if kind not in ALL_OPS:
        raise ValueError("Unknown operation: %s" % kind)
    data = {"op": kind, "id": op_id if op_id is not None else kind}
    data.update(fields)
    return data


class RenderQueueHost(object):
    """Interface every host implements."""

    name = "abstract"

    def snapshot(self):
        raise NotImplementedError

    def render_status(self):
        raise NotImplementedError

    def execute(self, ops, label="Render Queue"):
        raise NotImplementedError

    def save(self):
        raise NotImplementedError

    def start_render(self, show_window=True):
        raise NotImplementedError

    def open_comp(self, comp_id):
        raise NotImplementedError
