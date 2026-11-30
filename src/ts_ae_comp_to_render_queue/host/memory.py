"""
In-memory render queue host: the same contract and rules as After Effects, without it.

Used by tests, the demo and UI development. Its state is the same format the mock After Effects
in tests/ae_mock uses, so one set of contract tests runs against both and keeps them in step:

    {"version": str, "file": path or None, "displayStartFrame": int, "rendering": bool,
     "nextId": int, "templates": [names],
     "items":   [{"id", "type": "comp" | "folder", "name", "parentId", "selected",
                  comp only: "frameRate", "duration", "displayStartTime",
                             "workAreaStart", "workAreaDuration", "width", "height"}],
     "queue":   [{"compId", "status", "comment", "timeSpanSetting", "customStart",
                  "customDuration", "outputModules": [{"name", "path"}]}],
     "presets": {preset .aep path: {"moduleName": name}},   # preset files that exist
     "log":     [events: undo groups, saves, renders, viewer]}

Rules modelled (After Effects behaviour the services rely on):
- a new queue item needs output until a file is set; setting one queues it;
- render = True/False switches QUEUED and UNQUEUED, and fails on rendered items;
- the Time Span setting decides timeSpanStart/Duration; setting them directly makes it custom;
- duplicating a rendered item gives a queued copy at the end of the queue;
- removing a folder removes its comps and their queue items.
"""
import copy
import os

from . import base

COMP_TIME = base.TIME_SPAN_COMP
WORK_AREA = base.TIME_SPAN_WORK_AREA
CUSTOM = base.TIME_SPAN_CUSTOM
RENDERED = (base.DONE, base.USER_STOPPED, base.ERR_STOPPED, base.WILL_CONTINUE)


class MemoryHost(base.RenderQueueHost):
    name = "memory"

    def __init__(self, state):
        self.state = copy.deepcopy(state)
        self.state.setdefault("log", [])

    # ------------------------------------------------------------------ reading

    def _comp(self, comp_id):
        for item in self.state["items"]:
            if item["type"] == "comp" and item["id"] == comp_id:
                return item
        raise base.HostError("No comp with id %s" % comp_id)

    def _comp_data(self, comp):
        frame_duration = 1.0 / comp["frameRate"]
        return {
            "id": comp["id"], "name": comp["name"], "frameRate": comp["frameRate"],
            "frameDuration": frame_duration, "duration": comp["duration"],
            "displayStartFrame": self.state.get("displayStartFrame", 0)
            + int(round(comp.get("displayStartTime", 0) / frame_duration)),
            "displayStartTime": comp.get("displayStartTime", 0),
            "workAreaStart": comp["workAreaStart"], "workAreaDuration": comp["workAreaDuration"],
            "width": comp.get("width", 1920), "height": comp.get("height", 1080),
        }

    def _time_span(self, entry):
        comp = self._comp(entry["compId"])
        setting = entry.get("timeSpanSetting", COMP_TIME)
        if setting == WORK_AREA:
            return comp["workAreaStart"], comp["workAreaDuration"]
        if setting == CUSTOM:
            return entry["customStart"], entry["customDuration"]
        return 0, comp["duration"]

    def _item_data(self, entry, index):
        start, duration = self._time_span(entry)
        return {
            "index": index, "compId": entry["compId"], "status": entry["status"],
            "render": entry["status"] in (base.QUEUED, base.RENDERING),
            "comment": entry.get("comment", ""),
            "timeSpanSetting": entry.get("timeSpanSetting", COMP_TIME),
            "timeSpanStart": start, "timeSpanDuration": duration,
            "outputModules": [{"index": i + 1, "name": m["name"], "path": m.get("path")}
                              for i, m in enumerate(entry["outputModules"])],
            "comp": self._comp_data(self._comp(entry["compId"])),
        }

    def snapshot(self):
        path = self.state.get("file")
        queue = self.state["queue"]
        return copy.deepcopy({
            "project": {"name": os.path.basename(path) if path else None, "path": path,
                        "displayStartFrame": self.state.get("displayStartFrame", 0),
                        "hostVersion": self.state.get("version")},
            "rendering": bool(self.state.get("rendering")),
            "selectedCompIds": [i["id"] for i in self.state["items"]
                                if i["type"] == "comp" and i.get("selected")],
            "templates": list(self.state["templates"]) if queue else [],
            "items": [self._item_data(entry, i + 1) for i, entry in enumerate(queue)],
        })

    def render_status(self):
        return {"rendering": bool(self.state.get("rendering")),
                "items": [{"index": i + 1, "compId": e["compId"], "status": e["status"]}
                          for i, e in enumerate(self.state["queue"])]}

    # ------------------------------------------------------------------ operations

    def _resolve(self, locator):
        if not locator:
            raise base.HostError("No render queue item given")
        queue = self.state["queue"]
        index = locator.get("index")
        if isinstance(index, int) and 1 <= index <= len(queue) and queue[index - 1]["compId"] == locator["compId"]:
            return queue[index - 1]
        matches = [e for e in queue if e["compId"] == locator["compId"]]
        if len(matches) == 1:
            return matches[0]
        if not matches:
            raise base.HostError("The render queue item is gone (comp id %s)" % locator["compId"])
        raise base.HostError("The comp is in the render queue %d times and item %s has moved (ambiguous)"
                             % (len(matches), index))

    def _new_id(self):
        self.state["nextId"] = self.state.get("nextId", 1000) + 1
        return self.state["nextId"]

    def _remove_folder(self, folder_id):
        children = [i["id"] for i in self.state["items"] if i.get("parentId") == folder_id]
        self.state["items"] = [i for i in self.state["items"]
                               if i["id"] != folder_id and i.get("parentId") != folder_id]
        self.state["queue"] = [e for e in self.state["queue"] if e["compId"] not in children]

    def _ensure_template(self, request, cache):
        name = request["templateName"]
        if name in cache:
            return {"created": False}
        if not self.state["queue"]:
            raise base.HostError("The render queue is empty, so templates can't be read")
        if name in self.state["templates"]:
            cache.add(name)
            return {"created": False}
        folder_name = os.path.basename(request["presetPath"].replace("\\", "/"))
        folder = next((i for i in self.state["items"]
                       if i["type"] == "folder" and i["name"] == folder_name), None)
        if folder is None:
            preset = self.state.get("presets", {}).get(request["presetPath"])
            if preset is None:
                raise base.HostError("Preset file not found: %s" % request["presetPath"])
            folder = {"id": self._new_id(), "type": "folder", "name": folder_name, "parentId": None}
            comp = {"id": self._new_id(), "type": "comp", "name": "PRESET", "parentId": folder["id"],
                    "frameRate": 25, "duration": 1, "displayStartTime": 0, "workAreaStart": 0,
                    "workAreaDuration": 1}
            self.state["items"] += [folder, comp]
            self.state["queue"].append({"compId": comp["id"], "status": base.QUEUED, "comment": "",
                                        "timeSpanSetting": COMP_TIME,
                                        "outputModules": [{"name": preset["moduleName"], "path": "/tmp/preset"}]})
        preset_entry = next((e for e in self.state["queue"] if self._comp(e["compId"])["name"] == "PRESET"), None)
        if preset_entry is None:
            self._remove_folder(folder["id"])
            raise base.HostError("The preset project has no render queue item for a comp named PRESET")
        if name not in self.state["templates"]:
            self.state["templates"].append(name)
        self._remove_folder(folder["id"])
        cache.add(name)
        return {"created": True}

    @staticmethod
    def _module(entry, which):
        modules = entry["outputModules"]
        index = len(modules) if which in (None, "last") else which
        if not 1 <= index <= len(modules):
            raise base.HostError("No output module %s" % which)
        return modules[index - 1]

    def _run(self, request, cache):
        kind = request["op"]
        if kind == base.OP_ADD_COMP:
            self._comp(request["compId"])
            self.state["queue"].append({
                "compId": request["compId"], "status": base.NEEDS_OUTPUT, "comment": "",
                "timeSpanSetting": COMP_TIME,
                "outputModules": [{"name": self.state["templates"][0], "path": None}]})
            return {"index": len(self.state["queue"])}
        if kind == base.OP_ENSURE_TEMPLATE:
            return self._ensure_template(request, cache)

        entry = self._resolve(request.get("item"))
        if kind == base.OP_SET_RENDER:
            if entry["status"] in RENDERED or entry["status"] == base.RENDERING:
                raise base.HostError("The item has already been rendered")
            if request["render"]:
                if entry["status"] == base.NEEDS_OUTPUT:
                    raise base.HostError("The item needs an output before it can be queued")
                entry["status"] = base.QUEUED
            elif entry["status"] == base.QUEUED:
                entry["status"] = base.UNQUEUED
            return None
        if kind == base.OP_APPLY_TEMPLATE:
            module = self._module(entry, request.get("module") or 1)
            if request["templateName"] not in self.state["templates"]:
                raise base.HostError("Output module template not found: %s" % request["templateName"])
            module["name"] = request["templateName"]
            return None
        if kind == base.OP_SET_TIME_SPAN:
            mode = request["mode"]
            if mode == "comp":
                entry["timeSpanSetting"] = COMP_TIME
            elif mode == "work_area":
                entry["timeSpanSetting"] = WORK_AREA
            elif mode == "custom":
                entry["timeSpanSetting"] = CUSTOM
                entry["customStart"] = request["start"]
                entry["customDuration"] = request["duration"]
            else:
                raise base.HostError("Unknown time span mode: %s" % mode)
            return None
        if kind == base.OP_SET_OUTPUT:
            module = self._module(entry, request.get("module"))
            module["path"] = request["path"]
            if entry["status"] == base.NEEDS_OUTPUT:
                entry["status"] = base.QUEUED
            return {"path": request["path"]}
        if kind == base.OP_SET_COMMENT:
            entry["comment"] = str(request.get("comment") or "")
            return None
        if kind == base.OP_DUPLICATE:
            duplicate = copy.deepcopy(entry)
            if duplicate["status"] in RENDERED:
                duplicate["status"] = base.QUEUED
            if request.get("queue") and duplicate["status"] == base.UNQUEUED:
                duplicate["status"] = base.QUEUED
            self.state["queue"].append(duplicate)
            return {"index": len(self.state["queue"])}
        if kind == base.OP_REMOVE:
            self.state["queue"].remove(entry)
            return None
        raise base.HostError("Unknown operation: %s" % kind)

    def execute(self, ops, label="Render Queue"):
        results = []
        cache = set()
        self.state["log"].append(["undo", label])
        for request in ops:
            if request.get("op") not in base.ALL_OPS:
                raise ValueError("Unknown operation: %s" % request.get("op"))
            result = {"id": request.get("id"), "status": base.OK, "message": "", "value": None}
            try:
                result["value"] = self._run(request, cache)
            except base.HostError as error:
                result["status"] = base.FAILED
                result["message"] = "Error: %s" % error
            results.append(result)
        return results

    def save(self):
        if not self.state.get("file"):
            raise base.HostError("The project has never been saved")
        self.state["log"].append(["save", self.state["file"]])
        return {"path": self.state["file"]}

    def start_render(self, show_window=True):
        if self.state.get("rendering"):
            raise base.HostError("After Effects is already rendering")
        self.state["log"].append(["render", bool(show_window)])
        self.state["rendering"] = True
        return None

    def open_comp(self, comp_id):
        self._comp(comp_id)
        self.state["log"].append(["viewer", comp_id])
        return None
