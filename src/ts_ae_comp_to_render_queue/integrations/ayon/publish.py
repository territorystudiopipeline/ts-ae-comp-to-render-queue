"""The AYON side of publishing (services/publish.py has the plain-Python part).

The tool publishes with headless CookBook on Deadline, not through AYON's Publisher, so nothing
here creates AYON instances. ``AyonPublisher`` is what the session uses (``session.publisher``):

- ``product_types()`` / ``default_product_type()`` / ``default_review()``: from the project's
  ``aftereffects/create/RenderCreator`` settings, the same list AYON's own creator offers;
- ``workfile_context()``: the work file's folder path and task;
- ``resolve_context(comp_name)``: the publish context from the comp name (services/naming.py),
  looking folders and tasks up in AYON;
- ``sync(specs)``: store each item's publish settings in the project (one metadata record per
  comp), and work out the product names CookBook will give them. Returns
  ``{key: {"productName", "error"}}``;
- ``author()``: the AYON user, so the publish is made in their name on the farm.

Product names use CookBook's own ``cookbook.product_name``, with the host name ``aftereffects``,
so the window shows the names the farm publish will make. Without CookBook in the resolve, the
names aren't shown, and the farm publish still names the products.

Only call these on the GUI thread of the AYON After Effects host.
"""
import logging
import re

from ...services import naming
from ...services import publish as publish_service

logger = logging.getLogger(__name__)

HOST_NAME = "aftereffects"
# Every product type the tool offers is a render (plan D9: no "prerender" elements).
PRODUCT_BASE_TYPE = "render"


class AyonPublisher(object):
    """Publish settings and AYON lookups for the window."""

    def __init__(self, naming_settings=None):
        """Reads the current AYON context and the project's After Effects settings.

        Args:
            naming_settings (dict): The ``publish.naming`` setting.
        """
        from ayon_core.pipeline import get_current_context, get_current_project_name
        from ayon_core.settings import get_project_settings

        self.naming_settings = naming_settings or {}
        self.project_name = get_current_project_name()
        context = get_current_context()
        self._workfile = (context.get("folder_path"), context.get("task_name"))
        self._settings = get_project_settings(self.project_name)
        self._creator_settings = ((self._settings.get("aftereffects") or {}).get("create") or {}).get(
            "RenderCreator") or {}
        self._folders = {}
        self._tasks = {}

    def stub(self):
        from ayon_aftereffects.api import get_stub

        return get_stub()

    # ------------------------------------------------------------------ product types

    def product_types(self):
        """The product types offered, as ``[(product type, label)]``; the first is the default."""
        items = [(item["product_type"], item.get("label") or item["product_type"])
                 for item in self._creator_settings.get("product_type_items") or [] if item.get("product_type")]
        return items or [(PRODUCT_BASE_TYPE, "Render")]

    def default_product_type(self):
        return self.product_types()[0][0]

    def default_review(self):
        return bool(self._creator_settings.get("mark_for_review", True))

    def author(self):
        """The AYON user name, or None if it can't be read (CookBook then uses the farm's user)."""
        try:
            import ayon_api

            return ayon_api.get_user()["name"]
        except Exception:
            logger.warning("Couldn't read the AYON user name; publishes will be made by the farm's user.",
                           exc_info=True)
            return None

    # ------------------------------------------------------------------ context

    def workfile_context(self):
        return self._workfile

    def find_folders(self, names, under, folder_types=()):
        """``{name: [folder paths]}`` for folders named any of ``names`` below ``under``, in one query."""
        import ayon_api

        prefix = (under.rstrip("/") + "/") if under else "/"
        found = {}
        for folder in ayon_api.get_folders(self.project_name, folder_names=list(names),
                                           folder_types=list(folder_types) or None, fields={"path", "name"}):
            if folder["path"].startswith(prefix):
                found.setdefault(folder["name"], []).append(folder["path"])
        return found

    def folder(self, folder_path):
        """The AYON folder entity at a path (cached), or None."""
        if folder_path not in self._folders:
            import ayon_api

            self._folders[folder_path] = ayon_api.get_folder_by_path(
                self.project_name, folder_path, fields={"id", "name", "folderType", "path"})
        return self._folders[folder_path]

    def task(self, folder_path, task_name):
        """The AYON task entity on a folder (cached), or None."""
        key = (folder_path, task_name)
        if key not in self._tasks:
            import ayon_api

            folder = self.folder(folder_path)
            self._tasks[key] = ayon_api.get_task_by_name(
                self.project_name, folder["id"], task_name, fields={"name", "taskType"}) if folder else None
        return self._tasks[key]

    def task_exists(self, folder_path, task_name):
        return bool(task_name) and self.task(folder_path, task_name) is not None

    def tasks(self, folder_path):
        """The task names on a folder, sorted."""
        import ayon_api

        folder = self.folder(folder_path)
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

    # ------------------------------------------------------------------ product names

    def product_name(self, spec):
        """The product name CookBook will publish a spec as, or None when it can't be worked out here.

        Raises:
            ValueError: If the folder doesn't exist in AYON.
        """
        folder = self.folder(spec["folderPath"])
        if folder is None:
            raise ValueError("Folder not found: %s" % spec["folderPath"])
        try:
            from cookbook import product_name as cookbook_names
        except ImportError:
            return None
        task = self.task(spec["folderPath"], spec["task"]) if spec.get("task") else None
        profiles = self._settings["core"]["tools"]["creator"]["product_name_profiles"]
        try:
            name = cookbook_names.get_product_name(
                profiles, folder, task, task["taskType"] if task else None, spec["productType"],
                PRODUCT_BASE_TYPE, spec["variant"], extra_data={"composition": spec["compName"]},
                host_name=HOST_NAME)
        except TypeError:
            # A CookBook without host_name names products for the "cookbook" host instead
            logger.warning("This CookBook can't name products for After Effects; update it.")
            return None
        except cookbook_names.ProductNameError as error:
            raise ValueError(str(error))
        return re.sub(r"[^a-zA-Z0-9_.-]", "_", name)

    # ------------------------------------------------------------------ stored settings

    def records(self):
        """The tool's publish records in the project, as ``{comp id: record}``."""
        records = {}
        for meta in self.stub().get_metadata():
            if meta.get("id") == publish_service.RECORD_ID and meta.get("compId") is not None:
                records.setdefault(int(meta["compId"]), meta)
        return records

    def instance_state(self):
        """``{comp id: the stored publish settings}`` (spec keys), to show in the window."""
        return dict((comp_id, dict(record)) for comp_id, record in self.records().items())

    def sync(self, specs):
        results, named = {}, []
        for spec in specs:
            try:
                results[spec["key"]] = {"productName": self.product_name(spec), "error": None}
            except ValueError as error:
                results[spec["key"]] = {"productName": None, "error": str(error)}
                continue
            if spec["active"] and results[spec["key"]]["productName"]:
                named.append((spec["key"], spec["folderPath"], results[spec["key"]]["productName"]))
        duplicates = publish_service.duplicate_products(named)

        stub = self.stub()
        for spec in specs:
            result = results[spec["key"]]
            if spec["key"] in duplicates:
                result["error"] = duplicates[spec["key"]]
                spec = dict(spec, active=False)  # never publish two items as one product
            record = dict((key, value) for key, value in spec.items() if key != "key")
            record.update({"id": publish_service.RECORD_ID,
                           "instance_id": publish_service.record_id(spec["compId"]),
                           "productName": result["productName"]})
            stub.imprint(record["instance_id"], record)
        return results

    def remove(self, comp_ids):
        """Remove the publish records of comps that left the render queue."""
        stub = self.stub()
        records = self.records()
        for comp_id in comp_ids:
            if comp_id in records:
                stub.remove_instance(publish_service.record_id(comp_id))
