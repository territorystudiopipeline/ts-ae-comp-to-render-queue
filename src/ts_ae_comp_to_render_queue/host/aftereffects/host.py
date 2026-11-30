"""
After Effects implementation of the host contract (host/base.py).

Everything runs as ExtendScript (jsx/render_queue_ae.jsx) through a transport: AYON's panel
connection or AfterFX.com. Each method is one run, so calls stay coarse: one per snapshot, one per
batch of operations, one per poll while rendering.

Undo: every batch is one undo group, so Edit > Undo in After Effects reverts a whole apply.
"""
import logging
import os

from .. import base
from . import afterfx

logger = logging.getLogger(__name__)

LIBRARY = os.path.join(afterfx.JSX_DIR, "render_queue_ae.jsx")
SELFTEST = os.path.join(afterfx.JSX_DIR, "selftest_ae.jsx")

# Reads that should come back quickly: a stuck run reports an error instead of hanging the window.
QUICK_TIMEOUT = 60


class AEHost(base.RenderQueueHost):
    name = "aftereffects"

    def __init__(self, transport, log=None):
        self.transport = transport
        self.log = log or logger

    def _call(self, op, request=None, timeout=None, script=LIBRARY):
        value, _ = self.transport.run(script, {"op": op, "request": request or {}},
                                      timeout=timeout, strict=True, log=self.log)
        return value

    def self_test(self, output_folder=None, preset_path=None):
        """
        Check the After Effects behaviour this package assumes, on a temporary comp that's removed
        again (jsx/selftest_ae.jsx). Returns ``[{"name", "expected", "actual", "ok"}]``.
        """
        value = self._call("selftest", {"outputFolder": output_folder, "presetPath": preset_path},
                           script=SELFTEST)
        return (value or {}).get("checks") or []

    def ping(self):
        return self._call("ping", timeout=QUICK_TIMEOUT)

    def snapshot(self):
        return self._call("snapshot", timeout=QUICK_TIMEOUT)

    def render_status(self):
        return self._call("render_status", timeout=QUICK_TIMEOUT)

    def execute(self, ops, label="Render Queue"):
        ops = list(ops)
        for entry in ops:
            if entry.get("op") not in base.ALL_OPS:
                raise ValueError("Unknown operation: %s" % entry.get("op"))
        value = self._call("execute", {"ops": ops, "label": label})
        results = (value or {}).get("results") or []
        if len(results) != len(ops):
            raise base.HostError("After Effects returned %d results for %d operations"
                                 % (len(results), len(ops)))
        for entry, result in zip(ops, results):
            if result.get("status") != base.OK:
                self.log.warning("%s failed: %s", entry.get("op"), result.get("message"))
        return results

    def save(self):
        return self._call("save")

    def start_render(self, show_window=True):
        return self._call("start_render", {"showWindow": bool(show_window)}, timeout=QUICK_TIMEOUT)

    def open_comp(self, comp_id):
        return self._call("open_comp", {"compId": comp_id}, timeout=QUICK_TIMEOUT)
