"""
Turns the table's rows into one batch of host operations (Apply), and reads the results back
per row.

A row (plain data from the window)::

    {"key": row key, "item": locator, "include": bool, "preset": preset name,
     "frame_mode": frame_ranges mode, "frame_text": str, "use_comp_name": bool}

For each included row the batch:
1. queues the item again if it was left out (UNQUEUED);
2. imports the preset's output module template if After Effects doesn't have it yet;
3. applies the template to output module 1;
4. sets the time span;
5. sets the output path of the last output module (from the studio templates).

Rows that can't be applied (missing item, bad frame range, no output path...) get an error and no
operations. Two rows writing to the same file is an error for both.
"""
import collections
import re

from ..host import base
from ..output_paths import OutputPathError
from . import frame_ranges

ROW_STEPS = ("requeue", "template", "time_span", "output")
SINGLE_FRAME_TOKEN = re.compile(r"\.\[?#*\]?\.*")

RowResult = collections.namedtuple("RowResult", "key ok message output")


class ApplyPlan(object):
    def __init__(self):
        self.ops = []
        self.errors = {}         # key -> message, rows refused before anything ran
        self.outputs = {}        # key -> output path
        self.rows = []           # (key, template op id) of the rows with operations
        self.order = []          # keys of every included row, in table order
        self._templates = {}     # template name -> op id of its ensure_template

    def add(self, key, step, kind, **fields):
        op_id = "%s|%s" % (key, step) if key is not None else step
        self.ops.append(base.op(kind, op_id, **fields))
        return op_id

    def ensure_template(self, name, preset_path):
        if name not in self._templates:
            self._templates[name] = "template:%s" % name
            self.ops.append(base.op(base.OP_ENSURE_TEMPLATE, self._templates[name],
                                    templateName=name, presetPath=preset_path))
        return self._templates[name]


def single_frame_path(path):
    """An image sequence path made into one file: "shot_v001.[####].png" -> "shot_v001.png"."""
    return SINGLE_FRAME_TOKEN.sub(".", path)


def plan_apply(snapshot, rows, presets, path_for):
    """
    :param snapshot: host snapshot (the items the rows point at).
    :param rows: the table rows (see module docstring); excluded rows are ignored.
    :param presets: {preset name: preset .aep path}.
    :param path_for: ``path_for(item, preset_path, use_comp_name, render_scene)`` -> output path;
        raises OutputPathError.
    """
    plan = ApplyPlan()
    staged = []
    for row in rows:
        if not row.get("include"):
            continue
        key = row["key"]
        plan.order.append(key)
        item = base.find_item(snapshot["items"], row["item"])
        try:
            if item is None:
                raise ValueError("The render queue item is gone; refresh the table")
            if item["status"] not in base.EDITABLE_STATUSES:
                raise ValueError("The item is %s and can't be changed" % item["status"].lower())
            preset_path = presets.get(row.get("preset"))
            if not preset_path:
                raise ValueError("Pick a render format")
            time_span = frame_ranges.time_span_request(row["frame_mode"], row.get("frame_text"), item["comp"])
            output = path_for(item, preset_path, bool(row.get("use_comp_name")), False)
            if row["frame_mode"] == frame_ranges.SINGLE:
                output = single_frame_path(output)
        except (ValueError, OutputPathError) as error:
            plan.errors[key] = str(error)
            continue
        staged.append((row, item, preset_path, time_span, output))

    # Two rows must never write the same files
    by_output = collections.defaultdict(list)
    for row, _, _, _, output in staged:
        by_output[output.lower()].append(row["key"])
    for keys in by_output.values():
        if len(keys) > 1:
            for key in keys:
                plan.errors[key] = ("Writes to the same file as %d other row(s); tick Use Comp Name"
                                    % (len(keys) - 1))

    for row, item, preset_path, time_span, output in staged:
        key = row["key"]
        if key in plan.errors:
            continue
        locator = base.locator(item)
        if item["status"] == base.UNQUEUED:
            plan.add(key, "requeue", base.OP_SET_RENDER, item=locator, render=True)
        template_op = plan.ensure_template(row["preset"], preset_path)
        plan.add(key, "template", base.OP_APPLY_TEMPLATE, item=locator, templateName=row["preset"], module=1)
        plan.add(key, "time_span", base.OP_SET_TIME_SPAN, item=locator, **time_span)
        plan.add(key, "output", base.OP_SET_OUTPUT, item=locator, path=output, module="last")
        plan.outputs[key] = output
        plan.rows.append((key, template_op))
    return plan


def _message(result):
    message = result.get("message") or "Failed"
    return message[len("Error: "):] if message.startswith("Error: ") else message


def results_by_row(plan, results):
    """[RowResult] for every row in the plan, in table order, from host.execute results."""
    by_id = dict((r["id"], r) for r in results)
    out = dict((key, RowResult(key, False, message, None)) for key, message in plan.errors.items())
    for key, template_op in plan.rows:
        failure = None
        template = by_id.get(template_op)
        if template and template["status"] != base.OK:
            failure = "Template: " + _message(template)
        for step in ROW_STEPS:
            result = by_id.get("%s|%s" % (key, step))
            if failure is None and result is not None and result["status"] != base.OK:
                failure = _message(result)
        out[key] = RowResult(key, failure is None, failure or "Template applied", plan.outputs.get(key))
    return [out[key] for key in plan.order if key in out]
