"""services/render_follower.py and services/frames.py, driven by the in-memory host."""
import os

from ts_ae_comp_to_render_queue.host import base
from ts_ae_comp_to_render_queue.host.memory import MemoryHost
from ts_ae_comp_to_render_queue.services import frames
from ts_ae_comp_to_render_queue.services import render_follower as rf
from ts_ae_comp_to_render_queue.testing.demo_project import demo_state


class Clock(object):
    def __init__(self):
        self.now = 1000.0

    def __call__(self):
        return self.now


def setup_render(tmp_path):
    state = demo_state()
    state["queue"][1]["status"] = base.QUEUED          # sq010_titles: a movie
    state["queue"][1]["outputModules"][0]["path"] = str(tmp_path / "titles.mov")
    state["queue"][0]["outputModules"][0]["path"] = str(tmp_path / "sh010" / "sh010_v003.[####].exr")
    host = MemoryHost(state)
    snap = host.snapshot()
    entries = [{"key": "row%d" % i["index"], "item": base.locator(i),
                "outputs": [m["path"] for m in i["outputModules"]],
                "expected": int(round(i["timeSpanDuration"] * i["comp"]["frameRate"]))}
               for i in snap["items"] if i["status"] == base.QUEUED]
    return host, entries


def set_status(host, comp_id, status):
    next(e for e in host.state["queue"] if e["compId"] == comp_id)["status"] = status


def test_follows_a_render_to_the_end(tmp_path):
    host, entries = setup_render(tmp_path)
    clock = Clock()
    follower = rf.RenderFollower(entries, clock=clock)
    assert follower.sequence_outputs() == {"row1": [entries[0]["outputs"][0]]}

    started = follower.start()
    assert [(c.key, c.state) for c in started] == [("row1", rf.WAITING), ("row2", rf.WAITING)]
    host.start_render()

    set_status(host, 101, base.RENDERING)
    changes = follower.poll(host.render_status())
    assert [(c.key, c.state, c.message) for c in changes] == [("row1", rf.RENDERING, "Started")]
    assert follower.count_requests == [("row1", entries[0]["outputs"])]

    assert follower.set_frames("row1", 20) == rf.Change("row1", rf.RENDERING, "20/50 frames")

    clock.now += 75
    set_status(host, 101, base.DONE)
    set_status(host, 103, base.RENDERING)
    changes = follower.poll(host.render_status())
    assert [(c.key, c.state) for c in changes] == [("row1", rf.DONE), ("row2", rf.RENDERING)]
    assert changes[0].message == "1m 15s  ·  20/50 frames"
    assert follower.count_requests == [("row1", entries[0]["outputs"])]  # final count; movies have none

    clock.now += 5
    set_status(host, 103, base.ERR_STOPPED)
    host.state["rendering"] = False
    assert [(c.key, c.state, c.message) for c in follower.poll(host.render_status())] == [("row2", rf.FAILED, "5s")]
    assert not follower.finished
    assert follower.poll(host.render_status()) == []
    assert follower.finished
    assert follower.summary["counts"] == {rf.DONE: 1, rf.FAILED: 1}
    assert follower.summary["seconds"] == 80


def test_items_the_render_never_reached(tmp_path):
    host, entries = setup_render(tmp_path)
    follower = rf.RenderFollower(entries, count_frames=False)
    follower.start()
    assert follower.sequence_outputs() == {}
    set_status(host, 101, base.USER_STOPPED)
    follower.poll(host.render_status())           # nothing rendering: idle 1
    changes = follower.poll(host.render_status())  # idle 2: finished
    assert [(c.key, c.state, c.message) for c in changes] == [("row2", rf.NOT_RENDERED, "Not rendered")]
    assert follower.summary["counts"] == {rf.STOPPED: 1, rf.NOT_RENDERED: 1}


def test_an_item_removed_while_rendering_is_not_rendered(tmp_path):
    host, entries = setup_render(tmp_path)
    follower = rf.RenderFollower(entries)
    follower.start()
    host.state["rendering"] = True
    host.execute([base.op(base.OP_REMOVE, item=entries[1]["item"])])
    changes = follower.poll(host.render_status())
    assert [(c.key, c.state) for c in changes] == [("row2", rf.NOT_RENDERED)]


def test_find_status_uses_the_locator_rules():
    items = [{"index": 1, "compId": 7, "status": "DONE"}, {"index": 2, "compId": 8, "status": "QUEUED"},
             {"index": 3, "compId": 7, "status": "QUEUED"}]
    assert rf.find_status(items, {"index": 3, "compId": 7})["status"] == "QUEUED"
    assert rf.find_status(items, {"index": 1, "compId": 8})["index"] == 2   # moved, unique comp
    assert rf.find_status(items, {"index": 9, "compId": 7}) is None         # ambiguous


def test_frame_counting(tmp_path):
    folder = tmp_path / "out"
    folder.mkdir()
    path = str(folder / "shot_v001.[####].exr")
    (folder / "shot_v001.1001.exr").write_text("old")
    (folder / "shot_v001.1002.exr").write_text("old")
    (folder / "other_v001.1001.exr").write_text("x")
    baseline = frames.list_sequence(path)
    assert sorted(baseline) == ["shot_v001.1001.exr", "shot_v001.1002.exr"]

    (folder / "shot_v001.1003.exr").write_text("new")
    mtime = os.path.getmtime(str(folder / "shot_v001.1001.exr"))
    os.utime(str(folder / "shot_v001.1001.exr"), (mtime + 10, mtime + 10))  # re-rendered
    assert frames.count_written_frames(path, baseline) == 2

    assert frames.list_sequence(str(tmp_path / "missing" / "a.[####].exr")) == {}
    assert frames.list_sequence(str(folder / "movie.mov")) is None
    assert frames.sequence_pattern("/r/shot.[##].png")[1].match("shot.001.png")
    assert frames.format_seconds(3725) == "1h 02m"
