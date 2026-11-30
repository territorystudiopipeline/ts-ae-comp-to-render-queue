"""
A demo After Effects project in the in-memory host's state format (see host/memory.py).

A sequence-level work file with shot comps, a few render queue items in different states, and the
studio presets available for import. Shared by the in-memory host and the mock After Effects in
tests/ae_mock, so both start from the same project.
"""
import copy
import os

from ..host import base
from ..settings import PACKAGE_ROOT

PRESET_DIR = os.path.join(PACKAGE_ROOT, "presets")


def _comp(comp_id, name, duration=4.0, work_area=(1.0, 2.0), fps=25, display_start_time=0.0,
          selected=False):
    return {"id": comp_id, "type": "comp", "name": name, "parentId": None, "selected": selected,
            "frameRate": fps, "duration": duration, "displayStartTime": display_start_time,
            "workAreaStart": work_area[0], "workAreaDuration": work_area[1],
            "width": 1920, "height": 1080}


DEMO_STATE = {
    "version": "26.0x15",
    "file": "/projects/ABC/shots/sq010/_work/aftereffects/sq010_comp_v003.aep",
    "displayStartFrame": 0,
    "rendering": False,
    "nextId": 500,
    "templates": ["Lossless", "High Quality", "Lossless with Alpha"],
    "items": [
        _comp(101, "sq010_sh010_comp", display_start_time=40.0, selected=True),  # frames 1000..1099
        _comp(102, "sq010_sh020_comp", display_start_time=40.0, selected=True),
        _comp(103, "sq010_titles", duration=2.0, work_area=(0.0, 2.0)),
        _comp(104, "sq010_sh030_comp", display_start_time=40.0),
    ],
    "queue": [
        {"compId": 101, "status": base.QUEUED, "comment": "", "timeSpanSetting": base.TIME_SPAN_WORK_AREA,
         "outputModules": [{"name": "Lossless", "path": "/renders/sq010_sh010_comp_v003.[####].exr"}]},
        {"compId": 103, "status": base.NEEDS_OUTPUT, "comment": "", "timeSpanSetting": base.TIME_SPAN_COMP,
         "outputModules": [{"name": "Lossless", "path": None}]},
        {"compId": 104, "status": base.DONE, "comment": "", "timeSpanSetting": base.TIME_SPAN_COMP,
         "outputModules": [{"name": "Lossless", "path": "/renders/sq010_sh030_comp_v002.mov"}]},
        {"compId": 102, "status": base.UNQUEUED, "comment": "[Deadline 65a1b2c3d4e5f6a7b8c9d0e1 queued]",
         "timeSpanSetting": base.TIME_SPAN_COMP,
         "outputModules": [{"name": "Lossless", "path": "/renders/sq010_sh020_comp_v003.[####].exr"}]},
    ],
    "presets": {
        os.path.join(PRESET_DIR, name): {"moduleName": os.path.splitext(name)[0]}
        for name in ("exr_workingSpace_RGBA.aep", "mov_prores422_RGB.aep", "png_16bit_RGBA.aep")
    },
    "log": [],
}


# Template data for a sequence-level context, like integrations/ayon/context.py returns
DEMO_TEMPLATE_DATA = {
    "root": {"work": "/projects"}, "project": {"name": "ABC", "code": "abc"}, "user": {"name": "artist"},
    "folder": {"name": "sq010", "type": "Sequence", "path": "/shots/sq010", "parents": ["shots"]},
    "hierarchy": "shots", "task": {"name": "comp", "type": "Comp"}, "app": "aftereffects",
}


# AYON folders and their tasks, for the demo's publishing
DEMO_FOLDERS = {
    "/shots/sq010": ("Sequence", ["comp"]),
    "/shots/sq010/sq010_sh010": ("Shot", ["comp", "comp_wip", "gfx"]),
    "/shots/sq010/sq010_sh020": ("Shot", ["comp"]),
    "/shots/sq010/sq010_sh030": ("Shot", ["light"]),
    "/assets/characters/heroA": ("Asset", ["comp", "model"]),
    "/assets/master/heroA_master": ("MasterAsset", ["comp"]),
}


def demo_session(state=None):
    """A session on the in-memory host with the demo project (the demo command, UI tests)."""
    from ..host.memory import MemoryHost
    from ..services.session import Session, StaticContext
    from ..settings import load_settings
    from .fake_publisher import FakePublisher

    import tempfile

    template_data = copy.deepcopy(DEMO_TEMPLATE_DATA)
    template_data["root"]["work"] = os.path.join(tempfile.gettempdir(), "ts_rq_demo")  # writable
    host = MemoryHost(state or demo_state())
    settings = load_settings()
    publisher = FakePublisher(DEMO_FOLDERS, workfile=("/shots/sq010", "comp"),
                              naming_settings=(settings.get("publish") or {}).get("naming"))
    return Session(host, settings, StaticContext(template_data, "ABC", "ae_pool"), publisher=publisher)


def demo_state():
    """A fresh copy of the demo project."""
    return copy.deepcopy(DEMO_STATE)
