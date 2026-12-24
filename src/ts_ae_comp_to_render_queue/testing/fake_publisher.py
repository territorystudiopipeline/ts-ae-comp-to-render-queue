"""
A stand-in for integrations/ayon/publish.AyonPublisher: the demo and tests, without AYON.

Folders and tasks are a fixed list, product names follow the studio's profiles for the product
types After Effects offers, and the stored publish settings are kept in a dict.
"""
from ..services import naming
from ..services import publish as publish_service

# The studio's product name profiles (core/tools/creator) for the After Effects product types
NAME_TEMPLATES = {
    "graphics": "GFX_{composition}_",
    "slapcomp": "SLAP_{folder}_slap",
    "precomp": "PRC_{folder}_{variant}",
    "render": "render{task}{variant}",
}


class FakePublisher(object):
    def __init__(self, folders, workfile=("/shots/sq010", "comp"), naming_settings=None,
                 product_types=(("graphics", "Graphics"), ("slapcomp", "Slap Comp"), ("precomp", "PreComp"))):
        """
        :param folders: {folder path: [task names]}, or {folder path: (folder type, [task names])}.
        """
        self.folders = {}
        self.folder_types = {}
        for path, value in folders.items():
            folder_type, tasks = value if isinstance(value, tuple) else (None, value)
            self.folders[path] = list(tasks)
            self.folder_types[path] = folder_type or ("Shot" if path.count("/") > 2 else "Sequence")
        self.workfile = workfile
        self.naming_settings = naming_settings
        self._product_types = list(product_types)
        self.instances = {}   # comp id -> stored spec (with "productName")
        self.syncs = 0

    def product_types(self):
        return self._product_types

    def default_product_type(self):
        return self._product_types[0][0]

    def default_review(self):
        return True

    def author(self):
        return "jdoe"

    def workfile_context(self):
        return self.workfile

    def find_folders(self, names, under, folder_types=()):
        prefix = (under.rstrip("/") + "/") if under else "/"
        found = {}
        for path, folder_type in self.folder_types.items():
            name = path.rsplit("/", 1)[-1]
            if name in names and path.startswith(prefix) and (not folder_types or folder_type in folder_types):
                found.setdefault(name, []).append(path)
        return found

    def task_exists(self, folder_path, task):
        return task in self.folders.get(folder_path, [])

    def tasks(self, folder_path):
        return sorted(self.folders.get(folder_path, []))

    def search_folders(self, text, limit=200):
        text = (text or "").lower()
        return sorted(p for p in self.folders if text in p.rsplit("/", 1)[-1].lower())[:limit]

    def instance_state(self):
        return dict((comp_id, dict(spec)) for comp_id, spec in self.instances.items())

    def resolve_context(self, comp_name):
        return naming.resolve(comp_name, self.naming_settings, self.workfile[0], self.workfile[1],
                              self.find_folders, self.task_exists)

    def product_name(self, spec):
        if spec["folderPath"] not in self.folders:
            return None
        template = NAME_TEMPLATES.get(spec["productType"], NAME_TEMPLATES["render"])
        return template.format(composition=spec["compName"], folder=spec["folderPath"].rsplit("/", 1)[-1],
                               variant=spec["variant"], task=(spec.get("task") or "").capitalize())

    def sync(self, specs):
        self.syncs += 1
        results, named = {}, []
        for spec in specs:
            name = self.product_name(spec)
            results[spec["key"]] = {"productName": name,
                                    "error": None if name else "Folder not found: %s" % spec["folderPath"]}
            if name and spec["active"]:
                named.append((spec["key"], spec["folderPath"], name))
        duplicates = publish_service.duplicate_products(named)
        for spec in specs:
            result = results[spec["key"]]
            if result["error"]:
                continue
            if spec["key"] in duplicates:
                result["error"] = duplicates[spec["key"]]
                spec = dict(spec, active=False)
            self.instances[spec["compId"]] = dict(spec, productName=result["productName"])
        return results

    def remove(self, comp_ids):
        for comp_id in comp_ids:
            self.instances.pop(comp_id, None)
