"""
The host contract (host/base.py), run against both hosts:

- "memory": the in-memory host;
- "jsx": the real JSX library through the real bootstrap, on the mock After Effects (Duktape).

Same demo project, same expectations, so the in-memory host stays a faithful stand-in.
"""
import pytest

from ts_ae_comp_to_render_queue.host import base
from ts_ae_comp_to_render_queue.host.memory import MemoryHost
from ts_ae_comp_to_render_queue.testing.demo_project import PRESET_DIR, demo_state

pytest.importorskip("dukpy")
from ae_mock import MockAE  # noqa: E402


class Memory(object):
    def __init__(self, state):
        self.host = MemoryHost(state)

    @property
    def state(self):
        return self.host.state


class Jsx(object):
    def __init__(self, state):
        self.mock = MockAE(state)
        self.host = self.mock.host

    @property
    def state(self):
        return self.mock.state


@pytest.fixture(params=["memory", "jsx"])
def ae(request):
    return {"memory": Memory, "jsx": Jsx}[request.param](demo_state())


def item(snapshot, comp_id):
    return next(i for i in snapshot["items"] if i["compId"] == comp_id)


def run(ae, *ops):
    return ae.host.execute(list(ops), label="test")


# ---------------------------------------------------------------- reading

def test_snapshot(ae):
    snap = ae.host.snapshot()
    assert snap["project"]["name"] == "sq010_comp_v003.aep"
    assert snap["rendering"] is False
    assert snap["selectedCompIds"] == [101, 102]
    assert snap["templates"][0] == "Lossless"
    assert [i["status"] for i in snap["items"]] == [base.QUEUED, base.NEEDS_OUTPUT, base.DONE, base.UNQUEUED]
    first = snap["items"][0]
    assert first["index"] == 1
    assert first["timeSpanSetting"] == base.TIME_SPAN_WORK_AREA
    assert (first["timeSpanStart"], first["timeSpanDuration"]) == (1.0, 2.0)
    assert first["outputModules"] == [{"index": 1, "name": "Lossless", "path": "/renders/sq010_sh010_comp_v003.[####].exr"}]
    assert first["comp"]["displayStartFrame"] == 1000
    assert first["comp"]["frameDuration"] == pytest.approx(0.04)
    assert item(snap, 102)["comment"].startswith("[Deadline ")


def test_render_status(ae):
    status = ae.host.render_status()
    assert status["rendering"] is False
    assert status["items"][2] == {"index": 3, "compId": 104, "status": base.DONE}


def test_unicode_names_survive(ae):
    ae.state["items"][2]["name"] = u"sq010_títles \"quoted\" \\ back"
    assert item(ae.host.snapshot(), 103)["comp"]["name"] == u"sq010_títles \"quoted\" \\ back"


# ---------------------------------------------------------------- operations

def test_add_comp_needs_output_until_a_file_is_set(ae):
    results = run(ae, base.op(base.OP_ADD_COMP, compId=102))
    assert results[0]["status"] == base.OK and results[0]["value"] == {"index": 5}
    added = ae.host.snapshot()["items"][4]
    assert (added["compId"], added["status"]) == (102, base.NEEDS_OUTPUT)

    loc = base.locator(added)
    results = run(ae, base.op(base.OP_SET_OUTPUT, item=loc, path="/renders/new.[####].exr", module="last"))
    assert results[0]["value"] == {"path": "/renders/new.[####].exr"}
    assert ae.host.snapshot()["items"][4]["status"] == base.QUEUED


def test_set_render_switches_queued_and_unqueued(ae):
    snap = ae.host.snapshot()
    results = run(ae,
                  base.op(base.OP_SET_RENDER, "a", item=base.locator(item(snap, 101)), render=False),
                  base.op(base.OP_SET_RENDER, "b", item=base.locator(item(snap, 102)), render=True),
                  base.op(base.OP_SET_RENDER, "c", item=base.locator(item(snap, 104)), render=True),
                  base.op(base.OP_SET_RENDER, "d", item=base.locator(item(snap, 103)), render=True))
    assert [r["status"] for r in results] == [base.OK, base.OK, base.FAILED, base.FAILED]
    assert "already been rendered" in results[2]["message"]
    assert "needs an output" in results[3]["message"]
    after = ae.host.snapshot()
    assert item(after, 101)["status"] == base.UNQUEUED
    assert item(after, 102)["status"] == base.QUEUED


def test_time_span_modes(ae):
    loc = base.locator(item(ae.host.snapshot(), 101))
    run(ae, base.op(base.OP_SET_TIME_SPAN, item=loc, mode="comp"))
    first = item(ae.host.snapshot(), 101)
    assert (first["timeSpanSetting"], first["timeSpanStart"], first["timeSpanDuration"]) == (0, 0, 4.0)

    run(ae, base.op(base.OP_SET_TIME_SPAN, item=loc, mode="custom", start=0.4, duration=1.2))
    first = item(ae.host.snapshot(), 101)
    assert first["timeSpanSetting"] == base.TIME_SPAN_CUSTOM
    assert (first["timeSpanStart"], first["timeSpanDuration"]) == pytest.approx((0.4, 1.2))

    run(ae, base.op(base.OP_SET_TIME_SPAN, item=loc, mode="work_area"))
    first = item(ae.host.snapshot(), 101)
    assert (first["timeSpanStart"], first["timeSpanDuration"]) == (1.0, 2.0)

    results = run(ae, base.op(base.OP_SET_TIME_SPAN, item=loc, mode="sideways"))
    assert results[0]["status"] == base.FAILED


def test_ensure_template_imports_the_preset_once(ae):
    preset = PRESET_DIR + "/exr_workingSpace_RGBA.aep"
    items_before = len(ae.state["items"])
    queue_before = len(ae.state["queue"])
    loc = base.locator(item(ae.host.snapshot(), 101))
    results = run(ae,
                  base.op(base.OP_ENSURE_TEMPLATE, "t1", templateName="EXR", presetPath=preset),
                  base.op(base.OP_ENSURE_TEMPLATE, "t2", templateName="EXR", presetPath=preset),
                  base.op(base.OP_APPLY_TEMPLATE, "apply", item=loc, templateName="EXR"))
    assert [r["value"] for r in results[:2]] == [{"created": True}, {"created": False}]
    assert results[2]["status"] == base.OK
    assert "EXR" in ae.host.snapshot()["templates"]
    assert item(ae.host.snapshot(), 101)["outputModules"][0]["name"] == "EXR"
    # the imported preset project is cleaned up again
    assert len(ae.state["items"]) == items_before
    assert len(ae.state["queue"]) == queue_before

    results = run(ae, base.op(base.OP_ENSURE_TEMPLATE, templateName="Nope", presetPath="/missing.aep"),
                  base.op(base.OP_APPLY_TEMPLATE, item=loc, templateName="Nope"))
    assert [r["status"] for r in results] == [base.FAILED, base.FAILED]
    assert "not found" in results[0]["message"]


def test_duplicate_of_a_rendered_item_is_queued(ae):
    loc = base.locator(item(ae.host.snapshot(), 104))
    results = run(ae, base.op(base.OP_DUPLICATE, item=loc, queue=True))
    assert results[0]["value"] == {"index": 5}
    copy = ae.host.snapshot()["items"][4]
    assert (copy["compId"], copy["status"]) == (104, base.QUEUED)


def test_comment_and_remove(ae):
    snap = ae.host.snapshot()
    run(ae, base.op(base.OP_SET_COMMENT, item=base.locator(item(snap, 101)), comment="note"),
        base.op(base.OP_REMOVE, item=base.locator(item(snap, 103))))
    after = ae.host.snapshot()
    assert item(after, 101)["comment"] == "note"
    assert [i["compId"] for i in after["items"]] == [101, 104, 102]
    assert [i["index"] for i in after["items"]] == [1, 2, 3]


def test_locators_follow_items_that_moved(ae):
    snap = ae.host.snapshot()
    # removing item 1 shifts the rest; the old locators still find their items by comp
    results = run(ae, base.op(base.OP_REMOVE, "rm", item=base.locator(item(snap, 101))),
                  base.op(base.OP_SET_COMMENT, "c", item=base.locator(item(snap, 104)), comment="moved"),
                  base.op(base.OP_SET_COMMENT, "gone", item=base.locator(item(snap, 101)), comment="x"))
    assert [r["status"] for r in results] == [base.OK, base.OK, base.FAILED]
    assert "gone" in results[2]["message"]
    assert item(ae.host.snapshot(), 104)["comment"] == "moved"


def test_ambiguous_locator_fails(ae):
    snap = ae.host.snapshot()
    loc = base.locator(item(snap, 101))
    run(ae, base.op(base.OP_DUPLICATE, item=loc, queue=True))
    run(ae, base.op(base.OP_REMOVE, item={"index": 4, "compId": 102}))  # shift the queue
    results = run(ae, base.op(base.OP_SET_COMMENT, item={"index": 9, "compId": 101}, comment="?"))
    assert results[0]["status"] == base.FAILED and "ambiguous" in results[0]["message"]


def test_batch_is_one_undo_group_and_keeps_going(ae):
    snap = ae.host.snapshot()
    results = run(ae, base.op(base.OP_SET_COMMENT, "bad", item={"index": 1, "compId": 999}, comment="x"),
                  base.op(base.OP_SET_COMMENT, "good", item=base.locator(item(snap, 101)), comment="ok"))
    assert [(r["id"], r["status"]) for r in results] == [("bad", base.FAILED), ("good", base.OK)]
    assert [entry for entry in ae.state["log"] if entry[0] == "undo"] == [["undo", "test"]]


def test_unknown_operation_is_refused(ae):
    with pytest.raises(ValueError):
        ae.host.execute([{"op": "format_disk", "id": 1}])


# ---------------------------------------------------------------- project

def test_save_render_and_viewer(ae):
    ae.host.save()
    ae.host.start_render(show_window=False)
    assert ae.host.render_status()["rendering"] is True
    with pytest.raises(base.HostError):
        ae.host.start_render()
    ae.host.open_comp(103)
    events = [entry[0] for entry in ae.state["log"]]
    assert events.count("save") == 1 and events.count("render") == 1 and ["viewer", 103] in ae.state["log"]


def test_save_refuses_an_unsaved_project(ae):
    ae.state["file"] = None
    assert ae.host.snapshot()["project"]["path"] is None
    with pytest.raises(base.HostError):
        ae.host.save()
