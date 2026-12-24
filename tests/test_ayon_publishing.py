"""
Publish settings: naming rules, specs, duplicate products, and the session's publish sync (with
the stand-in publisher). The CookBook publish jobs are in test_cookbook_publish.py.
"""
import os

import pytest

from ts_ae_comp_to_render_queue.host import base
from ts_ae_comp_to_render_queue.services import naming
from ts_ae_comp_to_render_queue.services import publish as publish_service
from ts_ae_comp_to_render_queue.testing.demo_project import DEMO_FOLDERS, demo_session
from ts_ae_comp_to_render_queue.testing.fake_publisher import FakePublisher

REPO = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
RULES = {"rules": [{"match": "prefix", "scope": "project",
                    "folder_types": ["Shot", "Sequence", "Asset", "MasterAsset"]}],
         "task": "{workfile_task}"}


def resolve(comp_name, settings=RULES, folders=DEMO_FOLDERS, workfile=("/shots/sq010", "comp")):
    publisher = FakePublisher(folders, workfile=workfile, naming_settings=settings)
    return publisher.resolve_context(comp_name)


# ---------------------------------------------------------------- naming rules

def test_prefixes():
    assert naming.prefixes("sq010_sh010_comp") == ["sq010_sh010_comp", "sq010_sh010", "sq010"]
    assert naming.prefixes("comp") == ["comp"]
    assert naming.prefixes("") == []


def test_comp_names_pick_the_longest_matching_folder():
    assert resolve("sq010_sh010_comp") == naming.PublishContext(
        "/shots/sq010/sq010_sh010", "comp", naming.NAMING, "")
    assert resolve("sq010_sh020").folder_path == "/shots/sq010/sq010_sh020"
    # only the sequence matches: the sequence (here also the work file's folder)
    assert resolve("sq010_titles") == naming.PublishContext("/shots/sq010", "comp", naming.NAMING, "")


def test_assets_and_master_assets():
    assert resolve("heroA_turntable") == naming.PublishContext(
        "/assets/characters/heroA", "comp", naming.NAMING, "")
    assert resolve("heroA_master_beauty").folder_path == "/assets/master/heroA_master"


def test_no_match_keeps_the_work_file_context():
    assert resolve("titles_main") == naming.PublishContext("/shots/sq010", "comp", naming.WORKFILE, "")
    assert resolve("sq999_sh010_comp").source == naming.WORKFILE


def test_folder_types_limit_the_match():
    folders = dict(DEMO_FOLDERS, **{"/library/heroA": ("Library", ["comp"])})
    assert resolve("heroA_x", folders=folders).folder_path == "/assets/characters/heroA"
    anything = {"rules": [{"match": "prefix", "scope": "project"}]}
    context = resolve("heroA_x", anything, folders)
    assert context.source == naming.WORKFILE and "is the name of 2 folders" in context.message


def test_a_folder_without_the_task_is_flagged():
    context = resolve("sq010_sh030_comp")
    assert (context.folder_path, context.task, context.source) == ("/shots/sq010/sq010_sh030", None, naming.NAMING)
    assert "no task 'comp'" in context.message


def test_regex_rules_and_scopes():
    folders = dict(DEMO_FOLDERS, **{"/shots/sq020": ("Sequence", ["comp"]),
                                   "/shots/sq020/sh010": ("Shot", ["comp"]),
                                   "/shots/sq010/sh010": ("Shot", ["comp"])})
    children = {"rules": [{"match": "regex", "pattern": r"^(?P<folder>sh\d{3})", "scope": "children"}]}
    assert resolve("sh010_comp", children, folders).folder_path == "/shots/sq010/sh010"
    project = {"rules": [{"match": "regex", "pattern": r"^(?P<folder>sh\d{3})", "scope": "project"}]}
    assert "is the name of 2 folders" in resolve("sh010_comp", project, folders).message
    siblings = {"rules": [{"match": "regex", "pattern": r"^(?P<folder>sq\d{3})", "scope": "siblings"}]}
    assert resolve("sq020_end", siblings, folders).folder_path == "/shots/sq020"
    assert naming.search_root("siblings", "/shots") == ""
    with pytest.raises(ValueError):
        naming.search_root("galaxy", "/shots")
    with pytest.raises(ValueError):
        naming.candidate_names({"match": "telepathy"}, "x")


# ---------------------------------------------------------------- specs and duplicates

def test_publish_spec_defaults():
    item = {"compId": 101, "comp": {"name": "sq010_sh010_comp"}}
    context = naming.PublishContext("/shots/sq010/sq010_sh010", "comp", naming.NAMING, "")
    spec = publish_service.publish_spec(item, {"key": "r1", "publish": True}, context, "graphics")
    assert spec == {"key": "r1", "compId": 101, "compName": "sq010_sh010_comp", "folderPath": "/shots/sq010/sq010_sh010",
                    "task": "comp", "productType": "graphics", "variant": "Main", "active": True,
                    "review": True, "contextSource": naming.NAMING}


def test_duplicate_products():
    errors = publish_service.duplicate_products([
        ("a", "/shots/sq010/sh010", "SLAP_sh010_slap"), ("b", "/shots/sq010/sh010", "slap_SH010_slap"),
        ("c", "/shots/sq010/sh020", "SLAP_sh020_slap"), ("d", "/shots/sq010/sh010", "GFX_x_")])
    assert sorted(errors) == ["a", "b"]
    assert "2 items would publish SLAP_sh010_slap to /shots/sq010/sh010" in errors["a"]


# ---------------------------------------------------------------- the session

def rows_for(session, overrides=None):
    overrides = overrides or {}
    rows = []
    for item in session.refresh()["items"]:
        if item["status"] not in base.EDITABLE_STATUSES or "Deadline" in item["comment"]:
            continue
        row = {"key": "row%d" % item["compId"], "item": base.locator(item), "publish": True}
        row.update(overrides.get(item["compId"], {}))
        rows.append(row)
    return rows


def test_sync_publish():
    session = demo_session()
    rows = rows_for(session, {103: {"product_type": "precomp", "variant": "titles"}})
    results = session.sync_publish(rows)
    assert results["row101"]["productName"] == "GFX_sq010_sh010_comp_"    # graphics, the default
    assert results["row101"]["context"].folder_path == "/shots/sq010/sq010_sh010"
    assert results["row103"]["productName"] == "PRC_sq010_titles"
    assert results["row103"]["context"].folder_path == "/shots/sq010"   # the sequence
    instances = session.publisher.instances
    assert instances[101]["folderPath"] == "/shots/sq010/sq010_sh010" and instances[101]["active"]
    assert instances[103]["productType"] == "precomp"


def test_picked_context_and_publish_tick():
    session = demo_session()
    rows = rows_for(session, {101: {"context_source": naming.PICKED, "folder_path": "/shots/sq010/sq010_sh020",
                                    "task": "comp", "publish": False}})
    results = session.sync_publish(rows)
    assert results["row101"]["context"].source == naming.PICKED
    assert session.publisher.instances[101]["folderPath"] == "/shots/sq010/sq010_sh020"
    assert session.publisher.instances[101]["active"] is False


def test_two_slapcomps_on_one_shot_are_refused():
    session = demo_session()
    session.execute([base.op(base.OP_ADD_COMP, compId=102)], "add")
    session.host.state["items"][1]["name"] = "sq010_sh010_slap_b"   # comp 102 now also names shot sq010_sh010
    rows = rows_for(session, {101: {"product_type": "slapcomp"}, 102: {"product_type": "slapcomp"}})
    results = session.sync_publish(rows)
    assert "2 items would publish SLAP_sq010_sh010_slap" in results["row101"]["error"]
    assert results["row102"]["error"] == results["row101"]["error"]
    assert session.publisher.instances[101]["active"] is False   # never published twice


def test_without_a_publisher():
    from ts_ae_comp_to_render_queue.services.session import SessionError
    session = demo_session()
    session.publisher = None
    with pytest.raises(SessionError, match="needs AYON"):
        session.sync_publish([])
