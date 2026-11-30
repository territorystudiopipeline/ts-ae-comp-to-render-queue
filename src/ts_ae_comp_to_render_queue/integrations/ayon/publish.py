"""
Create or update AYON render instances for comps (the AYON side of services/publish.py).

The instances are made by AYON's After Effects "render" creator for now; plan phase 4 replaces it
with the tool's own creator. Until then, turn these off in the After Effects creator settings, or
the creator renames comps and changes their frame range and resolution:
``rename_comp_to_product_name`` and ``force_setting_values``.
"""
import logging

from ...services.publish import CREATOR, TARGET, plan

logger = logging.getLogger(__name__)


def publish_comps(comp_ids, variant="Main", review=True):
    """
    Give each comp a render instance that publishes existing frames, and save it to the project.

    Existing instances are switched to "frames" and re-activated. New ones are created with AYON's
    render creator for the current folder and task, always with the comp name in the product name.
    Only call this from the GUI thread of the AYON After Effects host.

    :returns: The number of instances created and the number updated.
    """
    from ayon_core.pipeline import registered_host
    from ayon_core.pipeline.create import CreateContext
    from ayon_aftereffects.api import get_stub

    context = CreateContext(registered_host(), discover_publish_plugins=False)
    existing, missing = plan(context.instances, comp_ids)

    for instances in existing.values():
        for instance in instances:
            instance.creator_attributes["render_target"] = TARGET
            instance["active"] = True

    if missing:
        stub = get_stub()
        # The creator works on the selected comps; select exactly ours, then restore.
        previous = [item.id for item in stub.get_selected_items(comps=True, folders=True, footages=True)]
        stub.select_items(missing)
        try:
            context.create(CREATOR, variant, pre_create_data={
                "use_selection": True,
                "use_composition_name": True,
                "render_target": TARGET,
                "mark_for_review": review,
            })
        finally:
            stub.select_items(previous)

    context.save_changes()
    updated = sum(len(instances) for instances in existing.values())
    logger.info("AYON publish: %d render instance(s) created, %d updated" % (len(missing), updated))
    return len(missing), updated
