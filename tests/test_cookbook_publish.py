"""
Publishing with headless CookBook: the publish file, the cookbook-publish Deadline job, its farm
environment, and the session sending it after a farm or a local render.
"""
import json
import os

import pytest

from ts_ae_comp_to_render_queue.host import base
from ts_ae_comp_to_render_queue.services import naming
from ts_ae_comp_to_render_queue.services import publish as publish_service
from ts_ae_comp_to_render_queue.services.deadline import jobs as deadline_jobs
from ts_ae_comp_to_render_queue.services.deadline import publish_job
from ts_ae_comp_to_render_queue.services.deadline import submit as deadline_submit
from ts_ae_comp_to_render_queue.settings import load_settings
from ts_ae_comp_to_render_queue.testing.demo_project import demo_session, demo_state

CONFIG = load_settings([]).get("publish")["cookbook"]
DEADLINE_SETTINGS = {"priority": "50", "pool": "ae_pool", "group": "ae", "chunk_size": "10",
                     "override_frame_list": True, "machine_list": "", "comment": "test"}


# ---------------------------------------------------------------- the publish file

def spec(**fields):
    context = naming.PublishContext("/shots/sq010/sq010_sh010", "comp", naming.NAMING, "")
    item = {"compId": 101, "comp": {"name": "sq010_sh010_comp"}}
    row = dict({"key": "r1", "publish": True}, **fields)
    return publish_service.publish_spec(item, row, context, "graphics")


def test_publish_file_sits_next_to_the_render_scene():
    assert publish_service.publish_file_path("/r/MainComp/exr/aep/MainComp.aep") == \
        "/r/MainComp/exr/aep/MainComp.publish.json"


def test_publish_data_holds_the_comp_name(tmp_path):
    data = publish_service.publish_data(spec(variant="titles"), "ABC", ["/r/x.[####].exr", None], (1001, 1050),
                                        "/r/aep/x.aep", "/w/sq010_comp_v003.aep", author="jdoe")
    assert data == {"version": 1, "project": "ABC", "compName": "sq010_sh010_comp", "folderPath": "/shots/sq010/sq010_sh010", "task": "comp",
                    "productType": "graphics", "variant": "titles", "review": True,
                    "outputs": ["/r/x.[####].exr"], "frameStart": 1001, "frameEnd": 1050,
                    "renderScene": "/r/aep/x.aep", "workfile": "/w/sq010_comp_v003.aep", "author": "jdoe"}
    path = tmp_path / "a" / "x.publish.json"
    publish_service.write_publish_file(str(path), data)
    assert json.loads(path.read_text()) == data


# ---------------------------------------------------------------- the Deadline job

def test_publish_arguments():
    arguments = publish_job.publish_arguments(CONFIG, "ABC", "X:/r/aep/My Comp.publish.json", author="jdoe",
                                              deadline_user="jdoe", batch_name="ABC - x")
    assert arguments == ('/c cookbook-publish.bat --project ABC --recipe graphics --collect '
                         '"X:/r/aep/My Comp.publish.json" --strict --author jdoe --deadline-user jdoe '
                         '--batch-name "ABC - x"')
    assert "--overwrite" in publish_job.publish_arguments(dict(CONFIG, overwrite=True, strict=False), "A", "f")
    assert "--strict" not in publish_job.publish_arguments(dict(CONFIG, strict=False), "A", "f")


def test_build_publish_job():
    job, plugin = publish_job.build_publish_job(CONFIG, "ABC - x.aep - comp - EXR", "ABC", "/c args",
                                                render_job_id="job1", batch_name="b",
                                                environment={"B": "2", "A": "1"})
    assert (job["Name"], job["Department"], job["Plugin"]) == ("ABC - x.aep - comp - EXR - Publish", "ABC",
                                                               "CommandLine")
    assert (job["JobDependencies"], job["BatchName"]) == ("job1", "b")
    assert (job["EnvironmentKeyValue0"], job["EnvironmentKeyValue1"]) == ("A=1", "B=2")
    assert plugin == {"Executable": "C:\\Windows\\System32\\cmd.exe", "Arguments": "/c args"}
    job, _ = publish_job.build_publish_job(CONFIG, "n", "ABC", "a")
    assert "JobDependencies" not in job and "BatchName" not in job


def test_farm_environment_leaves_ayon_out(tmp_path):
    ayon = tmp_path / "ayon"
    api = tmp_path / "deadline_api"
    (api / "Deadline").mkdir(parents=True)
    environ = {
        "AYON_SERVER_URL": "https://example", "AYON_API_KEY": "secret", "AYON_PROJECT_NAME": "ABC",
        "AYON_ROOT": str(ayon), "USERNAME": "jdoe", "TS_X": "1",
        "PATH": os.pathsep.join([str(ayon / "bin"), "/tools/cookbook/bin"]),
        "PYTHONPATH": os.pathsep.join([str(api), "/py/cookbook", str(ayon / "lib")]),
        "ONLY_AYON": str(ayon / "x"),
    }
    environment = publish_job.farm_environment(environ)
    assert environment == {"AYON_PROJECT_NAME": "ABC", "TS_X": "1", "PATH": "/tools/cookbook/bin",
                           "PYTHONPATH": "/py/cookbook", "TS_DEADLINE_API_PATH": str(api)}


# ---------------------------------------------------------------- the session

def saved_session(tmp_path, monkeypatch):
    state = demo_state()
    project = tmp_path / "sq010_comp_v003.aep"
    project.write_text("aep")
    state["file"] = str(project)
    session = demo_session(state)
    monkeypatch.setattr(session, "run_manifests", lambda *a, **k: None)
    monkeypatch.setattr(session, "path_for", lambda item, preset, scene: str(
        tmp_path / "renders" / item["comp"]["name"] / "exr" / "aep" / ("%s.aep" % item["comp"]["name"])))
    session.refresh()
    return session


def row(session, comp_id, **fields):
    item = next(i for i in session.snapshot["items"] if i["compId"] == comp_id)
    data = {"key": "row%d" % comp_id, "item": base.locator(item), "include": True, "preset": "EXR",
            "frame_mode": "work_area", "frame_text": "", "publish": True}
    data.update(fields)
    return data


@pytest.fixture
def submitted(monkeypatch):
    jobs = []

    def submit(connection, job_attrs, plugin_attrs, log=None):
        jobs.append((job_attrs, plugin_attrs))
        return "job%d" % len(jobs)

    monkeypatch.setattr(deadline_submit, "submit_job", submit)
    return jobs


def test_farm_render_is_followed_by_its_publish(tmp_path, monkeypatch, submitted):
    session = saved_session(tmp_path, monkeypatch)
    jobs, errors = session.prepare_deadline([row(session, 101)], DEADLINE_SETTINGS)
    assert errors == {}
    job = jobs[0]
    assert session.run_deadline_job(job) == "job1"
    assert job["publish_job_id"] == "job2" and "publish_error" not in job

    (render, _), (publish, plugin) = submitted
    assert render["BatchName"] == publish["BatchName"] == render["Name"]
    assert publish["Name"] == render["Name"] + " - Publish"
    assert publish["JobDependencies"] == "job1"
    publish_file = job["publish"]["file"]
    assert publish_file.endswith(os.path.join("aep", "sq010_sh010_comp.publish.json"))
    assert '--collect %s' % publish_file in plugin["Arguments"]
    data = json.loads(open(publish_file).read())
    assert (data["folderPath"], data["task"], data["productType"]) == ("/shots/sq010/sq010_sh010", "comp",
                                                                       "graphics")
    assert data["renderScene"] == job["render_scene_path"] and data["author"] == "jdoe"


def test_unticked_rows_send_no_publish(tmp_path, monkeypatch, submitted):
    session = saved_session(tmp_path, monkeypatch)
    jobs, _ = session.prepare_deadline([row(session, 101, publish=False)], DEADLINE_SETTINGS)
    assert jobs[0]["publish"] is None
    session.run_deadline_job(jobs[0])
    assert len(submitted) == 1 and "BatchName" not in submitted[0][0]


def test_a_failed_publish_submission_keeps_the_render(tmp_path, monkeypatch, submitted):
    session = saved_session(tmp_path, monkeypatch)
    jobs, _ = session.prepare_deadline([row(session, 101)], DEADLINE_SETTINGS)

    def write_fails(path, data):
        raise OSError("disk full")

    monkeypatch.setattr(publish_service, "write_publish_file", write_fails)
    assert session.run_deadline_job(jobs[0]) == "job1"
    assert "disk full" in jobs[0]["publish_error"]


def test_publishing_needs_a_task(tmp_path, monkeypatch):
    session = saved_session(tmp_path, monkeypatch)
    picked = row(session, 101, context_source=naming.PICKED, folder_path="/shots/sq010/sq010_sh010", task=None)
    jobs, errors = session.prepare_deadline([picked], DEADLINE_SETTINGS)
    assert jobs == [] and "Pick a task" in errors["row101"]


def test_local_render_publish_has_no_dependency(tmp_path, monkeypatch, submitted):
    session = saved_session(tmp_path, monkeypatch)
    jobs, errors = session.prepare_local_render([row(session, 101)])
    assert errors == {}
    assert session.submit_publish(jobs[0]["publish"]) == "job1"
    publish, _ = submitted[0]
    assert "JobDependencies" not in publish
    assert publish["Name"].endswith("sq010_sh010_comp - Publish")


def test_running_farm_jobs_block_a_new_render_of_the_same_files(tmp_path, monkeypatch):
    session = saved_session(tmp_path, monkeypatch)
    item = next(i for i in session.snapshot["items"] if i["compId"] == 101)
    # An earlier submission of the same comp, still rendering to the same files
    session.execute([base.op(base.OP_DUPLICATE, item=base.locator(item), queue=False)], "copy")
    copy = [i for i in session.snapshot["items"] if i["compId"] == 101][-1]
    session.execute([base.op(base.OP_SET_COMMENT, item=base.locator(copy),
                             comment=deadline_jobs.write_tag("", "job9", deadline_jobs.RENDERING))], "tag")
    jobs, errors = session.prepare_deadline([row(session, 101)], DEADLINE_SETTINGS)
    assert jobs == [] and "job9 is still rendering" in errors["row101"]

    session.update_job_tags({"job9": deadline_jobs.COMPLETED})
    jobs, errors = session.prepare_deadline([row(session, 101)], DEADLINE_SETTINGS)
    assert errors == {} and len(jobs) == 1
