"""
The tool's AYON creator: it replaces ayon-aftereffects' render creator (plan section 5).

One instance per render queue item the tool manages. Its product base type is ``render``, so AYON's
After Effects publish plug-ins (render collector, existing frames, review, integration) handle it as
usual. It always publishes the files already rendered at the item's output path (render target
"frames"); the tool renders them, locally or on Deadline.

Settings: it reads the same project settings as AYON's creator (``aftereffects/create/
RenderCreator``): ``product_type_items`` (the product types offered; the first is the default),
``mark_for_review`` and ``default_variants``. The ``enabled`` switch there is for AYON's creator
only; this one stays on.

Product names come from AYON's product name profiles (``core/tools/creator``) for each instance's own
folder and task, so the studio templates (``GFX_{Composition}_``, ``SLAP_{folder[name]}_slap``...)
apply. ``{Composition}`` is the comp name.

The plug-in file ayon_plugins/create/create_ts_render_queue.py only imports this class.
"""
import re

from ayon_core.lib import BoolDef, EnumDef, prepare_template_data
from ayon_core.pipeline import CreatedInstance, Creator, CreatorError
from ayon_core.pipeline.create import PRODUCT_NAME_ALLOWED_SYMBOLS

from ayon_aftereffects import api
from ayon_aftereffects.api.pipeline import cache_and_get_instances

from ...services import publish as publish_service

TOOL_DATA_KEY = "ts_render_queue"
# AYON's After Effects plug-in that requires the work file's context; this tool publishes to each
# item's own context instead (ValidatePublishContext checks it).
INSTANCE_IN_CONTEXT = "ValidateInstanceInContext"


def clean_composition_name(comp_name):
    """A comp name with the characters product names can't have removed."""
    return re.sub("[^{}]+".format(PRODUCT_NAME_ALLOWED_SYMBOLS), "", comp_name or "")


class RenderQueueCreator(Creator):
    identifier = publish_service.CREATOR
    label = "Render (Render Queue tool)"
    product_base_type = "render"
    product_type = "render"
    description = "Publish renders set up with the Render Queue tool"
    icon = "film"

    settings_category = "aftereffects"
    settings_name = "RenderCreator"   # the same settings as AYON's render creator

    create_allow_context_change = True
    mark_for_review = True
    default_variants = []

    def apply_settings(self, project_settings):
        super(RenderQueueCreator, self).apply_settings(project_settings)
        self.enabled = True  # 'enabled' there turns off AYON's creator, not this one
        if not self.default_variants:
            self.default_variants = [publish_service.DEFAULT_VARIANT]

    # ------------------------------------------------------------------ product types and names

    def product_types(self):
        """[(product type, label)] offered by this creator; the first is the default."""
        items = [(item.product_type, item.label or item.product_type) for item in self.get_product_type_items()]
        return items or [(self.product_base_type, "Render")]

    def default_product_type(self):
        return self.product_types()[0][0]

    def get_dynamic_data(self, project_name, folder_entity, task_entity, variant, host_name,
                         instance=None, project_entity=None, product_type=None):
        if instance is not None:
            return {"composition": instance.get("composition_name") or ""}
        return {"composition": "{composition}"}

    def product_name_for(self, spec):
        """The product name a spec would publish as (AYON's product name profiles)."""
        context = self.create_context
        folder = context.get_folder_entity(spec["folderPath"])
        if folder is None:
            raise CreatorError("Folder not found: %s" % spec["folderPath"])
        task = context.get_task_entity(spec["folderPath"], spec["task"]) if spec.get("task") else None
        name = self.get_product_name(
            context.get_current_project_name(), folder, task, spec["variant"],
            product_type=spec["productType"])
        composition = clean_composition_name(spec["compName"])
        return name.format(**prepare_template_data({"composition": composition}))

    # ------------------------------------------------------------------ instances

    def instance_data(self, spec, product_name):
        return {
            "folderPath": spec["folderPath"],
            "task": spec.get("task"),
            "variant": spec["variant"],
            "productName": product_name,
            "active": spec["active"],
            "members": [spec["compId"]],
            "composition_name": clean_composition_name(spec["compName"]),
            "creator_attributes": {"render_target": publish_service.TARGET,
                                   "mark_for_review": spec["review"]},
            "publish_attributes": {INSTANCE_IN_CONTEXT: {"active": False}},
            TOOL_DATA_KEY: {"contextSource": spec.get("contextSource")},
        }

    def create_from_spec(self, spec):
        """Create and store an instance for a spec. Returns the CreatedInstance."""
        product_name = self.product_name_for(spec)
        instance = CreatedInstance(spec["productType"], product_name, self.instance_data(spec, product_name),
                                   self, product_base_type=self.product_base_type)
        api.get_stub().imprint(instance.id, instance.data_to_store())
        self._add_instance_to_context(instance)
        return instance

    def update_from_spec(self, instance, spec):
        """Bring an existing instance in line with a spec (same product type). Saved by save_changes."""
        product_name = self.product_name_for(spec)
        for key, value in (("folderPath", spec["folderPath"]), ("task", spec.get("task")),
                           ("variant", spec["variant"]), ("productName", product_name),
                           ("active", spec["active"]),
                           ("composition_name", clean_composition_name(spec["compName"])),
                           (TOOL_DATA_KEY, {"contextSource": spec.get("contextSource")})):
            if instance.get(key) != value:
                instance[key] = value
        instance.creator_attributes["mark_for_review"] = spec["review"]
        instance.creator_attributes["render_target"] = publish_service.TARGET
        return instance

    def create(self, product_name, instance_data, pre_create_data):
        """Publisher > Create: an instance for each selected comp, in the chosen context."""
        stub = api.get_stub()
        comps = stub.get_selected_items(comps=True, folders=False, footages=False)
        if not comps:
            raise CreatorError("Select the comps to publish in the Project panel.")
        existing, missing = publish_service.plan(self.create_context.instances, [c.id for c in comps])
        if existing:
            names = ", ".join(c.name for c in comps if int(c.id) in existing)
            self.log.info("Already set up for publishing: %s", names)
        for comp in comps:
            if int(comp.id) not in missing:
                continue
            if not stub.add_comp_to_render_queue(comp.id):
                raise CreatorError("Could not add '%s' to the render queue." % comp.name)
            self.create_from_spec({
                "compId": int(comp.id), "compName": comp.name,
                "folderPath": instance_data["folderPath"], "task": instance_data.get("task"),
                "productType": instance_data.get("productType") or self.default_product_type(),
                "variant": instance_data.get("variant") or publish_service.DEFAULT_VARIANT,
                "active": True, "review": pre_create_data.get("mark_for_review", self.mark_for_review),
                "contextSource": "picked",
            })

    def collect_instances(self):
        for data in cache_and_get_instances(self):
            if data.get("creator_identifier") == self.identifier:
                self._add_instance_to_context(CreatedInstance.from_existing(data, self))

    def update_instances(self, update_list):
        stub = api.get_stub()
        for instance, _changes in update_list:
            stub.imprint(instance.get("instance_id"), instance.data_to_store())

    def remove_instances(self, instances):
        for instance in instances:
            self._remove_instance_from_context(instance)
            self.host.remove_instance(instance)

    # ------------------------------------------------------------------ attributes

    def get_instance_attr_defs(self):
        return [
            EnumDef("render_target", items={publish_service.TARGET: "Use existing frames"},
                    default=publish_service.TARGET, label="Render target"),
            BoolDef("mark_for_review", label="Review", default=self.mark_for_review),
        ]

    def get_pre_create_attr_defs(self):
        return [BoolDef("mark_for_review", label="Review", default=self.mark_for_review)]

    def get_detail_description(self):
        return """Publishes renders set up with the Render Queue tool.

        The tool sets each render queue item's format, frame range and output path, renders it
        (locally or on Deadline), and keeps one publish instance per item, with its own product
        type, variant and context (a shot, from a sequence work file). Publishing picks up the
        rendered files from the item's output path.

        Here: select comps in the Project panel to add them to the render queue and publish them;
        open the Render Queue tool to set their render format and render them.
        """
