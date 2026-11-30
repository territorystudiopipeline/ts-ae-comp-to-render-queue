"""
Python side of the Duktape stand-in for After Effects (tests only).

MockAE is a transport: it runs the real bootstrap and the real JSX library, exactly as
afterfx.run_bootstrapped writes them, against the object model in prelude.js. Its state is the
in-memory host's format, so the same demo projects drive both hosts.
"""
import copy
import os
import re

import dukpy

from ts_ae_comp_to_render_queue.host.aftereffects.host import AEHost
from ts_ae_comp_to_render_queue.host.aftereffects.transports import Transport

HERE = os.path.dirname(os.path.abspath(__file__))
with open(os.path.join(HERE, "prelude.js"), encoding="utf-8") as handle:
    PRELUDE = handle.read()
with open(os.path.join(HERE, "epilogue.js"), encoding="utf-8") as handle:
    EPILOGUE = handle.read()


class MockAE(Transport):
    name = "mock"

    def __init__(self, state):
        self.state = copy.deepcopy(state)
        self.state.setdefault("log", [])
        self.runs = 0
        self.host = AEHost(self)

    def deliver(self, bootstrap_path, result_path, timeout, script_name):
        with open(bootstrap_path, encoding="utf-8") as handle:
            bootstrap = handle.read()
        # After Effects reads the script the bootstrap names from disk; so does the mock.
        sources = {}
        for path in re.findall(r'new File\("([^"]+\.jsx)"\)', bootstrap):
            if os.path.isfile(path):
                with open(path, encoding="utf-8") as handle:
                    sources[path] = handle.read()
        out = dukpy.evaljs(PRELUDE + "\n" + bootstrap + "\n" + EPILOGUE,
                           state=self.state, sources=sources)
        self.state = out["state"]
        self.runs += 1
        for path, text in out["files"].items():
            with open(path, "w", encoding="utf-8") as handle:
                handle.write(text)
