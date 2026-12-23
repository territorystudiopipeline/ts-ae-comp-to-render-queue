"""
Services: frame ranges, the apply planner, local render preparation, Deadline jobs and the session.
Queue changes run on both hosts (in-memory, and the real JSX on the mock After Effects).
"""
import os

import pytest

from ts_ae_comp_to_render_queue.host import base
from ts_ae_comp_to_render_queue.host.memory import MemoryHost
from ts_ae_comp_to_render_queue.services import frame_ranges as fr
from ts_ae_comp_to_render_queue.services import planner
from ts_ae_comp_to_render_queue.services.deadline import jobs as deadline_jobs
from ts_ae_comp_to_render_queue.services.deadline import submit as deadline_submit
from ts_ae_comp_to_render_queue.services.session import Session, SessionError, StaticContext
from ts_ae_comp_to_render_queue.settings import load_settings
from ts_ae_comp_to_render_queue.testing.demo_project import demo_state

ROOT = "/mnt/projects"
TEMPLATE_DATA = {
    "root": {"work": ROOT}, "project": {"name": "ABC", "code": "abc"}, "user": {"name": "jdoe"},
    "folder": {"name": "sq010", "type": "Sequence", "path": "/shots/sq010", "parents": ["shots"]},
    "hierarchy": "shots", "task": {"name": "comp", "type": "Comp"}, "app": "aftereffects",
}
RENDERS = os.path.normpath(ROOT + "/ABC/shots/sq010/_work/aftereffects/renders/comp")
COMP_101 = {"id": 101, "name": "sq010_sh010_comp", "frameRate": 25, "frameDuration": 0.04, "duration": 4.0,
            "displayStartFrame": 1000, "displayStartTime": 40.0, "workAreaStart": 1.0,
            "workAreaDuration": 2.0, "width": 1920, "height": 1080}


# ---------------------------------------------------------------- frame ranges

def test_frame_ranges_are_inclusive():
    assert fr.comp_frames(COMP_101) == (1000, 1099)
    assert fr.work_area_frames(COMP_101) == (1025, 1074)
    assert fr.default_text(fr.WORK_AREA, COMP_101) == "1025 - 1074"
    assert fr.default_text(fr.COMP, COMP_101) == "1000 - 1099"
    assert fr.default_text(fr.CUSTOM, COMP_101, 1001, 1050) == "1001 - 1050"
    assert fr.default_text(fr.SINGLE, COMP_101, 1001) == "1001"


def test_custom_and_single_frame_time_spans():
    span = fr.time_span_request(fr.CUSTOM, "1010-1019", COMP_101)
    assert span["mode"] == "custom"
    assert span["start"] == pytest.approx(0.4) and span["duration"] == pytest.approx(0.4)   # 10 frames
    item = {"comp": COMP_101, "timeSpanStart": span["start"], "timeSpanDuration": span["duration"]}
    assert fr.item_frames(item) == (1010, 1019)   # what Deadline is sent matches what was typed
    single = fr.time_span_request(fr.SINGLE, "1050", COMP_101)
    assert single["start"] == pytest.approx(2.0) and single["duration"] == pytest.approx(0.04)
    assert fr.time_span_request(fr.WORK_AREA, "", COMP_101) == {"mode": "work_area"}


@pytest.mark.parametrize("mode, text, message", [
    (fr.CUSTOM, "1001", "range like"),
    (fr.CUSTOM, "1050 - 1010", "ends before"),
    (fr.CUSTOM, "900 - 1010", "outside the comp"),
    (fr.SINGLE, "10a", "one frame"),
    (fr.SINGLE, "1100", "outside the comp"),
])
def test_bad_frame_ranges(mode, text, message):
    with pytest.raises(fr.FrameRangeError, match=message):
        fr.parse(mode, text, COMP_101)


# ---------------------------------------------------------------- session on both hosts

@pytest.fixture(params=["memory", "jsx"])
def make_session(request, tmp_path):
    def make(state=None):
        state = state or demo_state()
        if request.param == "memory":
            host = MemoryHost(state)
        else:
            from ae_mock import MockAE
            host = MockAE(state).host
        session = Session(host, load_settings([]), StaticContext(TEMPLATE_DATA, "ABC", "ae_pool"))
        session.refresh()
        return session
    return make


@pytest.fixture
def no_folders(monkeypatch):
    """Apply makes output folders; keep them out of the real file system."""
    made = []
    monkeypatch.setattr(os, "makedirs", lambda path, exist_ok=False: made.append(path))
    return made


def row(session, comp_id, **fields):
    item = next(i for i in session.snapshot["items"] if i["compId"] == comp_id)
    data = {"key": "row%d" % comp_id, "item": base.locator(item), "include": True, "preset": "EXR",
            "frame_mode": fr.WORK_AREA, "frame_text": "", "publish": False}
    data.update(fields)
    return data


def test_apply(make_session, no_folders):
    session = make_session()
    rows = [row(session, 101), row(session, 103, preset="prores 422", frame_mode=fr.COMP),
            row(session, 104), row(session, 102, include=False)]
    results = session.apply(rows)
    assert [(r.key, r.ok) for r in results] == [("row101", True), ("row103", True), ("row104", False)]
    assert results[0].output == os.path.join(RENDERS, "sq010_sh010_comp", "exr", "sq010_sh010_comp.[####].exr")
    assert "done and can't be changed" in results[2].message

    items = dict((i["compId"], i) for i in session.snapshot["items"])
    assert items[101]["outputModules"][0] == {"index": 1, "name": "EXR", "path": results[0].output}
    assert items[103]["status"] == base.QUEUED   # had no output, now queued
    assert items[103]["outputModules"][0]["name"] == "prores 422"
    assert items[103]["outputModules"][0]["path"].endswith(os.path.join("sq010_titles", "mov", "sq010_titles.mov"))
    assert items[103]["timeSpanSetting"] == base.TIME_SPAN_COMP
    assert items[102]["status"] == base.UNQUEUED  # left out of Apply
    assert {"EXR", "prores 422"} <= set(session.snapshot["templates"])
    assert os.path.dirname(results[0].output) in no_folders


def test_apply_refuses_rows_that_would_overwrite_each_other(make_session, no_folders):
    session = make_session()
    session.execute([base.op(base.OP_ADD_COMP, compId=101)], "add")   # the same comp queued twice
    first, second = [i for i in session.snapshot["items"] if i["compId"] == 101][:2]
    results = session.apply([dict(row(session, 101), key="a", item=base.locator(first)),
                             dict(row(session, 101), key="b", item=base.locator(second))])
    assert [r.ok for r in results] == [False, False]
    assert "same file" in results[0].message


def test_apply_reports_bad_rows_and_carries_on(make_session, no_folders):
    session = make_session()
    results = session.apply([row(session, 101, frame_mode=fr.CUSTOM, frame_text="nope"),
                             row(session, 103, preset="Not a preset"),
                             row(session, 101, key="gone", item={"index": 1, "compId": 999})])
    assert [r.ok for r in results] == [False, False, False]
    assert "range like" in results[0].message
    assert "render format" in results[1].message
    assert "gone" in results[2].message


def test_single_frame_writes_one_file(make_session, no_folders):
    session = make_session()
    result = session.apply([row(session, 101, frame_mode=fr.SINGLE, frame_text="1050")])[0]
    assert result.ok and result.output.endswith("sq010_sh010_comp.exr")


def test_add_remove_requeue_and_clear(make_session):
    session = make_session()
    # 101 is queued already; 102 only has a farm (unqueued) item, so it's added again
    assert session.add_selected_comps() == 1
    assert session.add_selected_comps() == 0
    assert len(session.snapshot["items"]) == 5

    done = next(i for i in session.snapshot["items"] if i["compId"] == 104)
    farm = next(i for i in session.snapshot["items"] if i["compId"] == 102 and i["comment"])
    session.requeue([base.locator(done), base.locator(farm)])
    items = session.snapshot["items"]
    assert items[-1]["compId"] == 104 and items[-1]["status"] == base.QUEUED   # a queued copy
    farm_after = next(i for i in items if i["compId"] == 102 and i["index"] == farm["index"])
    assert (farm_after["status"], farm_after["comment"]) == (base.QUEUED, "")

    assert session.clear_finished() == 1   # the Done item
    assert [i["status"] for i in session.snapshot["items"]].count(base.DONE) == 0
    session.remove([base.locator(session.snapshot["items"][0])])
    assert len(session.snapshot["items"]) == 4


def test_clear_finished_removes_completed_farm_jobs(make_session):
    session = make_session()
    job_id = deadline_jobs.read_tag(next(i for i in session.snapshot["items"] if i["compId"] == 102)["comment"])[0]
    assert session.clear_finished({job_id: deadline_jobs.FAILED}) == 1   # only the Done item
    assert session.clear_finished({job_id: deadline_jobs.COMPLETED}) == 1


# ---------------------------------------------------------------- local render

class FakeScripts(object):
    def __init__(self, fail=False):
        self.runs = []
        self.fail = fail

    def run(self, script, args=None, timeout=None, strict=True, log=None):
        self.runs.append((os.path.basename(script), args))
        if self.fail:
            raise RuntimeError("AfterFX.com broke")
        return None, []


def saved_state(tmp_path):
    state = demo_state()
    project = tmp_path / "sq010_comp_v003.aep"
    project.write_text("aep")
    state["file"] = str(project)
    return state


def test_local_render(make_session, tmp_path, monkeypatch):
    session = make_session(saved_state(tmp_path))
    scripts = FakeScripts()
    session._script_transport = scripts
    monkeypatch.setattr(session, "path_for", lambda item, preset, scene: str(
        tmp_path / "renders" / ("%s.aep" % item["comp"]["name"] if scene else "x.[####].exr")))

    rows = [row(session, 101), row(session, 103), row(session, 102, include=False)]
    session.execute([base.op(base.OP_SET_RENDER, item=rows[2]["item"], render=True)], "queue it")
    jobs, errors = session.prepare_local_render(rows)
    assert [j["key"] for j in jobs] == ["row101"]          # 103 still needs an output
    assert errors == {}
    assert next(i for i in session.snapshot["items"] if i["compId"] == 102)["status"] == base.UNQUEUED

    session.run_local_job(jobs[0])
    assert (tmp_path / "renders" / "sq010_sh010_comp.aep").read_text() == "aep"
    assert scripts.runs == [("generate_manifest_for_all_comps.jsx",
                             {"comps": [{"name": "sq010_sh010_comp", "id": 101,
                                         "output_location": str(tmp_path / "renders")}]})]

    session._script_transport = FakeScripts(fail=True)
    with pytest.raises(RuntimeError, match="manifest for 'sq010_sh010_comp'.*AfterFX.com broke"):
        session.run_local_job(jobs[0])


def test_local_render_needs_a_saved_project(make_session):
    state = demo_state()
    state["file"] = None
    with pytest.raises(SessionError, match="Save the project"):
        make_session(state).prepare_local_render([])


def test_follow_render(make_session):
    session = make_session()
    follower = session.follow_render()
    assert [e["key"] for e in follower.entries] == [(1, 101)]
    assert follower.entries[0]["expected"] == 50


# ---------------------------------------------------------------- Deadline

DEADLINE_SETTINGS = {"priority": "50", "pool": "ae_pool", "group": "ae", "chunk_size": "10",
                     "override_frame_list": True, "machine_list": "", "comment": "test"}


def test_check_item():
    item = {"status": base.QUEUED, "comp": {"name": "sq010_sh010_comp"}}
    deadline_submit.check_item(item)
    for name, message in ((" sh010", "spaces"), ("sh-010", "special characters")):
        with pytest.raises(deadline_submit.SubmitCheckError, match=message):
            deadline_submit.check_item({"status": base.QUEUED, "comp": {"name": name}})
    with pytest.raises(deadline_submit.SubmitCheckError, match="not queued"):
        deadline_submit.check_item({"status": base.UNQUEUED, "comp": {"name": "sh010"}})


def test_output_attrs():
    assert deadline_submit.output_attrs(["X:\\renders\\v001\\comp.[####].exr", None, "/r/a.mov"]) == {
        "OutputDirectory0": "X:\\renders\\v001", "OutputFilename0": "comp.####.exr",
        "OutputDirectory1": "/r", "OutputFilename1": "a.mov"}


def test_build_job_sends_the_rendered_frames():
    item = {"index": 1, "compId": 101, "status": base.QUEUED, "comp": COMP_101,
            "timeSpanStart": 0.4, "timeSpanDuration": 0.4,
            "outputModules": [{"index": 1, "name": "EXR", "path": "/r/sq010_sh010_comp_v003.[####].exr"}]}
    project = {"name": "sq010_comp_v003.aep", "hostVersion": "26.0x15"}
    defaults = load_settings([]).get("deadline_defaults")
    job, plugin = deadline_submit.build_job(item, project, DEADLINE_SETTINGS, defaults, "/r/scene.aep",
                                            project_label="ABC", user="jdoe")
    assert job["Frames"] == "1010-1019"
    assert job["Name"] == "ABC - sq010_comp_v003.aep - sq010_sh010_comp - EXR"
    assert (job["Pool"], job["Department"], job["UserName"]) == ("ae_pool", "ABC", "jdoe")
    assert (job["OutputDirectory0"], job["OutputFilename0"]) == ("/r", "sq010_sh010_comp_v003.####.exr")
    assert (job["ChunkSize"], job["MachineLimit"]) == ("10", 0)
    assert (plugin["SceneFile"], plugin["Comp"], plugin["Version"]) == ("/r/scene.aep", "sq010_sh010_comp", "26.0")


def test_prepare_submit_and_link(make_session, tmp_path, monkeypatch):
    session = make_session(saved_state(tmp_path))
    session._script_transport = FakeScripts()
    # Apply isn't needed: the demo item 101 is queued with an output
    monkeypatch.setattr(session, "path_for", lambda item, preset, scene: str(tmp_path / "scene.aep"))
    jobs, errors = session.prepare_deadline([row(session, 101), row(session, 103)], DEADLINE_SETTINGS)
    assert [j["key"] for j in jobs] == ["row101"]
    assert "not queued" in errors["row103"]
    assert jobs[0]["job_attrs"]["Frames"] == "1025-1074"
    assert jobs[0]["job_attrs"]["Pool"] == "ae_pool"

    submitted = []
    monkeypatch.setattr(deadline_submit, "submit_job",
                        lambda connection, job, plugin, log=None: submitted.append(
                            (connection["host"], connection["port"], connection["use_tls"])) or "job123")
    steps = []
    assert session.run_deadline_job(jobs[0], progress=steps.append) == "job123"
    assert submitted == [("territory.render.sparkcloud.studio", 4434, True)]
    assert steps == ["Copying render scene…", "Manifests in AE…", "Submitting…"]
    assert session._script_transport.runs[0][1]["comps"][0]["name"] == "sq010_sh010_comp"
    assert [r[0] for r in session._script_transport.runs] == [
        "generate_manifest_for_all_comps.jsx", "generate_manifest_from_comps.jsx"]

    session.link_jobs([(jobs[0]["item"], "job123")])
    linked = session.item(jobs[0]["item"])
    assert (linked["status"], linked["comment"]) == (base.UNQUEUED, "[Deadline job123 queued]")
    session.update_job_tags({"job123": deadline_jobs.RENDERING})
    assert session.item(jobs[0]["item"])["comment"] == "[Deadline job123 rendering]"


def test_run_job_names_the_failed_step(tmp_path):
    job = {"comp_name": "sq010_sh010_comp", "project_path": str(tmp_path / "missing.aep"),
           "render_scene_path": str(tmp_path / "out" / "scene.aep"), "manifest_args": {},
           "job_attrs": {}, "plugin_attrs": {}}
    with pytest.raises(RuntimeError, match="render scene backup for comp 'sq010_sh010_comp'"):
        deadline_submit.run_job(job, lambda *a: None, lambda *a: "id")
