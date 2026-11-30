"""
Publishing through AYON: what each render queue item's AYON instance should look like.

Plain Python, no AYON imports: integrations/ayon/publish.py applies the specs through the tool's
creator (integrations/ayon/creator.py). Every render queue item the tool manages has one instance
(plan D4). It publishes the files already rendered at the item's output path (render target
"frames"); the window's "Publish" tick is the instance's active flag.

A spec::

    {"key": row key, "compId", "compName", "folderPath", "task", "productType", "variant",
     "active": bool, "review": bool, "contextSource": naming.WORKFILE | NAMING | PICKED}
"""
import collections

CREATOR = "ts_render_queue"
TARGET = "frames"
DEFAULT_VARIANT = "Main"


def instance_comp_id(instance):
    """The comp id a render instance publishes, or None."""
    members = instance.get("members") or []
    try:
        return int(members[0])
    except (IndexError, TypeError, ValueError):
        return None


def plan(instances, comp_ids, creator=CREATOR):
    """
    Split comps into those that already have an instance of ``creator`` and those that need one.

    :returns: ``(existing, missing)``: ``{comp_id: [instances]}`` and the comp ids without one, in
        the order given.
    """
    wanted = [int(comp_id) for comp_id in comp_ids]
    existing = {}
    for instance in instances:
        if getattr(instance, "creator_identifier", None) != creator:
            continue
        comp_id = instance_comp_id(instance)
        if comp_id in wanted:
            existing.setdefault(comp_id, []).append(instance)
    missing = [comp_id for comp_id in dict.fromkeys(wanted) if comp_id not in existing]
    return existing, missing


def instance_spec(item, row, context, default_product_type, default_review=True):
    """
    The spec for one row.

    :param item: the row's snapshot item.
    :param row: the row's settings (window): "publish", "product_type", "variant", "review".
    :param context: the row's naming.PublishContext.
    """
    return {
        "key": row["key"],
        "compId": item["compId"],
        "compName": item["comp"]["name"],
        "folderPath": context.folder_path,
        "task": context.task,
        "productType": row.get("product_type") or default_product_type,
        "variant": (row.get("variant") or "").strip() or DEFAULT_VARIANT,
        "active": bool(row.get("publish")),
        "review": bool(row.get("review", default_review)),
        "contextSource": context.source,
    }


def duplicate_products(named):
    """
    Items that would publish the same product (plan D10), e.g. two ``slapcomp`` items on one
    shot: product names like ``SLAP_{folder[name]}_slap`` have no variant or comp name.

    :param named: ``[(key, folder path, product name)]`` for the active items.
    :returns: ``{key: message}``.
    """
    groups = collections.defaultdict(list)
    for key, folder_path, product_name in named:
        groups[((folder_path or "").lower(), (product_name or "").lower())].append((key, folder_path, product_name))
    errors = {}
    for entries in groups.values():
        if len(entries) > 1:
            for key, folder_path, product_name in entries:
                errors[key] = ("%d items would publish %s to %s; change a variant or product type"
                               % (len(entries), product_name, folder_path))
    return errors
