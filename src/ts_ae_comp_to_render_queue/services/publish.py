"""Publishing renders with headless CookBook (decision 0001 in the studio knowledge).

The tool doesn't make AYON publish instances. For each render queue item ticked to publish it:

1. keeps the item's publish settings (product type, variant, folder, task) in the After Effects
   project, so they come back when the window is reopened (integrations/ayon/publish.py);
2. writes a publish file next to the item's render scene copy when it's rendered (publish_data);
3. submits a Deadline job that runs ``cookbook-publish`` on that file
   (services/deadline/publish_job.py): after the render job for farm renders, straight away for
   local renders.

CookBook works out the comp name from the output file names and gives each product the next AYON
version: the output paths carry no work file version.

Plain Python, no AYON imports.

A spec, one per row::

    {"key": row key, "compId", "compName", "folderPath", "task", "productType", "variant",
     "active": bool, "review": bool, "contextSource": naming.WORKFILE | NAMING | PICKED}
"""
import collections
import json
import os

DEFAULT_VARIANT = "Main"

# The publish settings kept in the After Effects project, one record per comp. AYON's After
# Effects host only lists metadata whose "id" is its own instance id, so it ignores these.
RECORD_ID = "ts_render_queue.publish"

# Written into every publish file, so CookBook can refuse files it doesn't understand.
PUBLISH_FILE_VERSION = 1
PUBLISH_FILE_SUFFIX = ".publish.json"


def record_id(comp_id):
    """The id of a comp's publish record in the project's metadata.

    Args:
        comp_id (int): The comp's After Effects item id.

    Returns:
        str: The record id, e.g. ``"ts_render_queue.publish:12"``.
    """
    return "%s:%s" % (RECORD_ID, comp_id)


def publish_spec(item, row, context, default_product_type, default_review=True):
    """The publish settings of one row.

    Args:
        item (dict): The row's snapshot item.
        row (dict): The row's settings from the window: "publish", "product_type", "variant",
            "review".
        context (naming.PublishContext): Where the row publishes to.
        default_product_type (str): Used when the row has no product type.
        default_review (bool): Used when the row doesn't say.

    Returns:
        dict: The spec (see the module docstring).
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
    """Finds items that would publish the same product (plan D10).

    For example two ``slapcomp`` items on one shot: product names like
    ``SLAP_{folder[name]}_slap`` have no variant or comp name.

    Args:
        named (list of tuple): ``(key, folder path, product name)`` for the active items.

    Returns:
        dict: ``{key: message}`` for each item that clashes.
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


def publish_file_path(render_scene_path):
    """Where an item's publish file goes: next to its render scene copy.

    Args:
        render_scene_path (str): The render scene ``.aep``, e.g. ``.../exr/aep/MainComp.aep``.

    Returns:
        str: The publish file, e.g. ``.../exr/aep/MainComp.publish.json``.
    """
    return os.path.splitext(render_scene_path)[0] + PUBLISH_FILE_SUFFIX


def publish_data(spec, project_name, outputs, frame_range, render_scene_path, workfile_path, author=None):
    """What CookBook needs to publish one item's render.

    It holds every value CookBook's recipe and wolfkrow's templates need, so CookBook doesn't
    read any of them from the file names. ``compName`` fills ``{ae_comp_name}`` and
    ``{Composition}``.

    Args:
        spec (dict): The item's spec (publish_spec).
        project_name (str): The AYON project.
        outputs (list of str): The item's output paths, with After Effects' frame token
            (``[####]``) in image sequences.
        frame_range (tuple): ``(first, last)`` frame rendered.
        render_scene_path (str): The project copy the render is made from. It's published with
            the render as the work file that made it.
        workfile_path (str): The artist's work file the copy was saved from, for reference.
        author (str): The artist's AYON user name, or None.

    Returns:
        dict: The publish file's contents.
    """
    return {
        "version": PUBLISH_FILE_VERSION,
        "project": project_name,
        "compName": spec["compName"],
        "folderPath": spec["folderPath"],
        "task": spec.get("task"),
        "productType": spec["productType"],
        "variant": spec["variant"],
        "review": bool(spec.get("review")),
        "outputs": [path for path in outputs if path],
        "frameStart": int(frame_range[0]),
        "frameEnd": int(frame_range[1]),
        "renderScene": render_scene_path,
        "workfile": workfile_path,
        "author": author,
    }


def write_publish_file(path, data):
    """Writes a publish file, creating its folder if needed.

    Args:
        path (str): From publish_file_path.
        data (dict): From publish_data.
    """
    os.makedirs(os.path.dirname(path), exist_ok=True)
    with open(path, "w", encoding="utf-8") as handle:
        json.dump(data, handle, indent=2, sort_keys=True)
