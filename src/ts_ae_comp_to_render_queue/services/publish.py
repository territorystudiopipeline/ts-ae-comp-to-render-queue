"""
Which comps need a new AYON render instance and which already have one.

Plain Python, no AYON imports: integrations/ayon/publish.py does the AYON side. Each render queue
item the tool manages gets one instance, which publishes the files already rendered at its output
path (render target "frames"); "Publish with AYON" is that instance's active flag.

Until the tool's own creator exists (plan phase 4), instances are made with AYON's After Effects
"render" creator.
"""

CREATOR = "render"
TARGET = "frames"


def instance_comp_id(instance):
    """The comp id a render instance publishes, or None."""
    members = instance.get("members") or []
    try:
        return int(members[0])
    except (IndexError, TypeError, ValueError):
        return None


def plan(instances, comp_ids):
    """
    Split comps into those that already have a render instance and those that need one.

    :param instances: The create context's instances (anything with ``creator_identifier`` and
        ``get``, such as ``CreatedInstance``).
    :param comp_ids: The comps to publish.
    :returns: ``(existing, missing)``: ``{comp_id: [instances]}`` and the comp ids without one,
        in the order given.
    """
    wanted = [int(comp_id) for comp_id in comp_ids]
    existing = {}
    for instance in instances:
        if getattr(instance, "creator_identifier", None) != CREATOR:
            continue
        comp_id = instance_comp_id(instance)
        if comp_id in wanted:
            existing.setdefault(comp_id, []).append(instance)
    missing = [comp_id for comp_id in dict.fromkeys(wanted) if comp_id not in existing]
    return existing, missing
