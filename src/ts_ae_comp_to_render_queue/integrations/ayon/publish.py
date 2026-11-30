"""
The AYON side of publishing (services/publish.py has the plain-Python part).

``AyonPublisher`` is what the session uses (``session.publisher``):

- ``product_types()`` / ``default_product_type()`` / ``default_review()``: from the tool's creator,
  i.e. the project's ``aftereffects/create/RenderCreator`` settings;
- ``workfile_context()``: the work file's folder path and task;
- ``resolve_context(comp_name)``: the publish context from the comp name (services/naming.py),
  looking folders and tasks up in AYON;
- ``sync(specs)``: create, update or replace each item's instance through the tool's creator, then
  save them into the project. Returns ``{key: {"productName", "error"}}``.

Only call these on the GUI thread of the AYON After Effects host.
"""
import logging

from ...services import naming
from ...services import publish as publish_service

logger = logging.getLogger(__name__)


class AyonPublisher(object):
    def __init__(self, naming_settings=None):
        from ayon_core.pipeline import get_current_context, get_current_project_name

        self.naming_settings = naming_settings or {}
        self.project_name = get_current_project_name()
        context = get_current_context()
        self._workfile = (context.get("folder_path"), context.get("task_name"))
        self._create_context = None

    # ------------------------------------------------------------------ the creator

    def create_context(self, reset=False):
        from ayon_core.pipeline import registered_host
        from ayon_core.pipeline.create import CreateContext

        if self._create_context is None:
            self._create_context = CreateContext(registered_host(), discover_publish_plugins=False)
        elif reset:
            self._create_context.reset(discover_publish_plugins=False)
        return self._create_context

    def creator(self):
        creator = self.create_context().creators.get(publish_service.CREATOR)
        if creator is None:
            raise RuntimeError("The Render Queue creator isn't registered: check that "
                               "TS_AYON_CREATE_PATHS reaches AYON (plan section 4)")
        return creator

    def product_types(self):
        return self.creator().product_types()

    def default_product_type(self):
        return self.creator().default_product_type()

    def default_review(self):
        return bool(self.creator().mark_for_review)

    # ------------------------------------------------------------------ context

    def workfile_context(self):
        return self._workfile

    def find_folders(self, names, under, folder_types=()):
        """{name: [folder paths]} for folders named any of ``names`` below ``under``, in one query."""
        import ayon_api

        prefix = (under.rstrip("/") + "/") if under else "/"
        found = {}
        for folder in ayon_api.get_folders(self.project_name, folder_names=list(names),
                                           folder_types=list(folder_types) or None, fields={"path", "name"}):
            if folder["path"].startswith(prefix):
                found.setdefault(folder["name"], []).append(folder["path"])
        return found

    def task_exists(self, folder_path, task_name):
        if not task_name:
            return False
        return self.create_context().get_task_entity(folder_path, task_name) is not None

    def tasks(self, folder_path):
        """The task names on a folder, sorted."""
        import ayon_api

        folder = ayon_api.get_folder_by_path(self.project_name, folder_path, fields={"id"})
        if not folder:
            return []
        return sorted(task["name"] for task in ayon_api.get_tasks(self.project_name, folder_ids=[folder["id"]],
                                                                  fields={"name"}))

    def search_folders(self, text, limit=200):
        """Folder paths whose name contains ``text`` (case-insensitive), for the context picker."""
        import ayon_api

        text = (text or "").lower()
        paths = [folder["path"] for folder in ayon_api.get_folders(self.project_name, fields={"path", "name"})
                 if text in folder["name"].lower()]
        return sorted(paths)[:limit]

    def resolve_context(self, comp_name):
        folder_path, task = self._workfile
        return naming.resolve(comp_name, self.naming_settings, folder_path, task,
                              self.find_folders, self.task_exists)

    # ------------------------------------------------------------------ instances

    def instances_by_comp(self):
        """{comp id: the tool's instance}, after a fresh read of the project."""
        context = self.create_context(reset=True)
        by_comp = {}
        for instance in context.instances:
            if instance.creator_identifier == publish_service.CREATOR:
                comp_id = publish_service.instance_comp_id(instance)
                if comp_id is not None:
                    by_comp.setdefault(comp_id, instance)
        return by_comp

    def instance_state(self):
        """{comp id: the tool instance's current values} (spec keys), to show in the window."""
        state = {}
        for comp_id, instance in self.instances_by_comp().items():
            state[comp_id] = {
                "productType": instance.product_type, "productName": instance.get("productName"),
                "variant": instance.get("variant"), "folderPath": instance.get("folderPath"),
                "task": instance.get("task"), "active": bool(instance.get("active", True)),
                "review": bool(instance.creator_attributes.get("mark_for_review")),
                "contextSource": (instance.get("ts_render_queue") or {}).get("contextSource"),
            }
        return state

    def sync(self, specs):
        from ayon_core.pipeline.create import CreatorError

        creator = self.creator()
        by_comp = self.instances_by_comp()
        results = {}
        named = []
        for spec in specs:
            try:
                results[spec["key"]] = {"productName": creator.product_name_for(spec), "error": None}
            except CreatorError as error:
                results[spec["key"]] = {"productName": None, "error": str(error)}
                continue
            if spec["active"]:
                named.append((spec["key"], spec["folderPath"], results[spec["key"]]["productName"]))
        duplicates = publish_service.duplicate_products(named)

        for spec in specs:
            result = results[spec["key"]]
            if result["error"]:
                continue
            if spec["key"] in duplicates:
                result["error"] = duplicates[spec["key"]]
                spec = dict(spec, active=False)  # never publish two items as one product
            instance = by_comp.get(spec["compId"])
            try:
                if instance is not None and instance.product_type != spec["productType"]:
                    creator.remove_instances([instance])  # product types can't change in place
                    instance = None
                if instance is None:
                    creator.create_from_spec(spec)
                else:
                    creator.update_from_spec(instance, spec)
            except CreatorError as error:
                result["error"] = str(error)
        self.create_context().save_changes()
        return results

    def remove(self, comp_ids):
        """Remove the instances of comps that left the render queue."""
        by_comp = self.instances_by_comp()
        instances = [by_comp[c] for c in comp_ids if c in by_comp]
        if instances:
            self.creator().remove_instances(instances)
