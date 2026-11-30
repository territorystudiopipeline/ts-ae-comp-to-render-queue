"""
Phase 4, AYON publishing: naming rules, instance specs, duplicate products, the session's publish
sync (with the stand-in publisher), the publish validators and the creator.

The creator is tested against minimal stand-ins for the AYON modules it imports, so this checks
the tool's own logic, not AYON; a real AYON publish is the check for the rest.
"""
import importlib
import importlib.util
import os
import sys
import types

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

def test_instance_spec_defaults():
    item = {"compId": 101, "comp": {"name": "sq010_sh010_comp"}}
    context = naming.PublishContext("/shots/sq010/sq010_sh010", "comp", naming.NAMING, "")
    spec = publish_service.instance_spec(item, {"key": "r1", "publish": True}, context, "graphics")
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


# ---------------------------------------------------------------- publish plug-ins

def _plugin_module():
    try:
        import pyblish.api  # noqa: F401
    except ImportError:
        api = types.ModuleType("pyblish.api")
        sys.modules["pyblish"] = types.ModuleType("pyblish")
        sys.modules["pyblish"].api = api
        sys.modules["pyblish.api"] = api
    api = sys.modules["pyblish.api"]
    if not hasattr(api, "discover"):  # a stand-in (pyblish isn't installed): fill in what's used
        for name in ("InstancePlugin", "ContextPlugin"):
            if not hasattr(api, name):
                setattr(api, name, type(name, (object,), {}))
        api.ValidatorOrder = getattr(api, "ValidatorOrder", 1)
    path = os.path.join(REPO, "ayon_plugins", "publish", "validate_render_queue_publish.py")
    spec = importlib.util.spec_from_file_location("ts_rq_validate_publish", path)
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


class Inst(object):
    def __init__(self, **data):
        self.data = dict({"creator_identifier": "ts_render_queue", "active": True}, **data)


def test_validator_logic():
    plugin = _plugin_module()
    assert plugin.context_problems(Inst(folderEntity={"id": 1}, task="comp", taskEntity={"id": 2})) == []
    assert "doesn't exist" in plugin.context_problems(Inst(folderPath="/x"))[0]
    assert "no task" in plugin.context_problems(Inst(folderEntity={"id": 1}, folderPath="/x", task="comp"))[0]
    clashes = plugin.duplicate_groups([
        Inst(folderPath="/s/sh010", productName="SLAP_sh010_slap", label="a"),
        Inst(folderPath="/s/sh010", productName="SLAP_sh010_slap", label="b"),
        Inst(folderPath="/s/sh020", productName="SLAP_sh020_slap", label="c")])
    assert clashes == [("/s/sh010", "SLAP_sh010_slap", ["a", "b"])]
    assert not plugin.is_tool_instance(Inst(creator_identifier="render"))
    assert not plugin.is_tool_instance(Inst(active=False))


def test_plugins_are_discovered():
    pyblish_api = pytest.importorskip("pyblish.api")
    if not hasattr(pyblish_api, "discover"):
        pytest.skip("pyblish isn't installed (a stand-in is loaded)")
    os.environ["PYBLISHPLUGINPATH"] = os.path.join(REPO, "ayon_plugins", "publish")
    pyblish_api.register_host("aftereffects")
    names = {p.__name__ for p in pyblish_api.discover()}
    assert {"ValidatePublishContext", "ValidateUniqueProducts", "CollectTSRenderQueueTimeSpan"} <= names


# ---------------------------------------------------------------- the creator

class FakeStub(object):
    def __init__(self):
        self.imprinted = {}

    def imprint(self, item_id, data):
        self.imprinted[item_id] = data


@pytest.fixture
def creator_module(monkeypatch):
    """Import integrations/ayon/creator.py with minimal stand-ins for the AYON modules."""
    stub = FakeStub()

    def prepare_template_data(pairs):
        out = {}
        for key, value in pairs.items():
            out[key] = value
            out[key.capitalize()] = value[:1].upper() + value[1:]
            out[key.upper()] = value.upper()
        return out

    class AttrDef(object):
        def __init__(self, key, **kwargs):
            self.key, self.kwargs = key, kwargs

    class CreatorError(Exception):
        pass

    class Item(object):
        def __init__(self, product_type, label):
            self.product_type, self.label = product_type, label

    class Creator(object):
        product_type_items = []

        def __init__(self, create_context):
            self.create_context = create_context
            self.added = []

        def get_product_type_items(self):
            return [Item(**i) if isinstance(i, dict) else i for i in self.product_type_items]

        def apply_settings(self, project_settings):
            for key, value in project_settings["aftereffects"]["create"]["RenderCreator"].items():
                setattr(self, key, value)

        def get_product_name(self, project, folder, task, variant, product_type=None):
            # AYON fills the profile with get_dynamic_data(): "{composition}" without an instance
            dynamic = self.get_dynamic_data(project, folder, task, variant, None)
            templates = {"graphics": "GFX_{Composition}_", "slapcomp": "SLAP_{folder}_slap"}
            data = prepare_template_data(dynamic)
            data["folder"] = folder["name"]
            return templates[product_type].format(**data)

        def _add_instance_to_context(self, instance):
            self.added.append(instance)

    class CreatedInstance(dict):
        def __init__(self, product_type, product_name, data, creator, product_base_type=None):
            super(CreatedInstance, self).__init__(data)
            self.product_type, self.product_base_type = product_type, product_base_type
            self["productName"] = product_name
            self.id = "inst-%s" % data["members"][0]
            self.creator_attributes = dict(data["creator_attributes"])

        def data_to_store(self):
            return dict(self, productType=self.product_type)

    modules = {
        "ayon_core": types.ModuleType("ayon_core"),
        "ayon_core.lib": types.SimpleNamespace(BoolDef=AttrDef, EnumDef=AttrDef,
                                               prepare_template_data=prepare_template_data),
        "ayon_core.pipeline": types.SimpleNamespace(CreatedInstance=CreatedInstance, Creator=Creator,
                                                    CreatorError=CreatorError),
        "ayon_core.pipeline.create": types.SimpleNamespace(PRODUCT_NAME_ALLOWED_SYMBOLS="a-zA-Z0-9_.",
                                                           CreatorError=CreatorError),
        "ayon_aftereffects": types.ModuleType("ayon_aftereffects"),
        "ayon_aftereffects.api": types.SimpleNamespace(get_stub=lambda: stub),
        "ayon_aftereffects.api.pipeline": types.SimpleNamespace(cache_and_get_instances=lambda c: []),
    }
    for name, module in modules.items():
        monkeypatch.setitem(sys.modules, name, module)
    monkeypatch.delitem(sys.modules, "ts_ae_comp_to_render_queue.integrations.ayon.creator", raising=False)
    module = importlib.import_module("ts_ae_comp_to_render_queue.integrations.ayon.creator")
    module.stub = stub
    return module


class FakeCreateContext(object):
    def get_folder_entity(self, path):
        return {"name": path.rsplit("/", 1)[-1], "path": path} if path in DEMO_FOLDERS else None

    def get_task_entity(self, path, task):
        return {"name": task} if task in DEMO_FOLDERS.get(path, (None, []))[1] else None

    def get_current_project_name(self):
        return "ABC"


def test_creator(creator_module):
    creator = creator_module.RenderQueueCreator(FakeCreateContext())
    creator.apply_settings({"aftereffects": {"create": {"RenderCreator": {
        "enabled": False, "mark_for_review": True, "default_variants": [],
        "product_type_items": [{"product_type": "graphics", "label": "Graphics"},
                               {"product_type": "slapcomp", "label": "Slap Comp"}]}}}})
    assert creator.enabled is True                         # AYON's switch doesn't turn this one off
    assert creator.default_variants == ["Main"]
    assert creator.product_types() == [("graphics", "Graphics"), ("slapcomp", "Slap Comp")]
    assert creator.default_product_type() == "graphics"

    spec = {"key": "r", "compId": 101, "compName": "sq010_sh010 comp!", "folderPath": "/shots/sq010/sq010_sh010",
            "task": "comp", "productType": "graphics", "variant": "Main", "active": True, "review": True,
            "contextSource": naming.NAMING}
    assert creator.product_name_for(spec) == "GFX_sq010_sh010comp_"
    assert creator.product_name_for(dict(spec, productType="slapcomp")) == "SLAP_sq010_sh010_slap"
    with pytest.raises(Exception, match="Folder not found"):
        creator.product_name_for(dict(spec, folderPath="/nowhere"))

    instance = creator.create_from_spec(spec)
    stored = creator_module.stub.imprinted[instance.id]
    assert stored["members"] == [101] and stored["folderPath"] == "/shots/sq010/sq010_sh010"
    assert stored["creator_attributes"] == {"render_target": "frames", "mark_for_review": True}
    assert stored["publish_attributes"] == {"ValidateInstanceInContext": {"active": False}}
    assert stored["productType"] == "graphics" and creator.added == [instance]

    creator.update_from_spec(instance, dict(spec, variant="B", active=False, review=False))
    assert (instance["variant"], instance["active"]) == ("B", False)
    assert instance.creator_attributes["mark_for_review"] is False
