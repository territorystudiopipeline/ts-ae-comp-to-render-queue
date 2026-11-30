"""
The publish context of a render queue item, worked out from its comp name.

Renders always go to the work file's context (output_paths); only publishing goes to the item's own
context. An artist in a sequence work file names comps after shots (``sh010_comp``), and each comp
publishes to its shot. The rules come from the ``publish_context`` setting::

    {"rules": [{"pattern": "^(?P<folder>sh\\\\d{3,4})(?:_|$)", "scope": "children"}],
     "task": "{workfile_task}"}

- ``pattern`` must have a ``folder`` group: the folder *name* to look for.
- ``scope``: where to look: ``children`` (under the work file's folder), ``siblings`` (under its
  parent) or ``project`` (anywhere; the name must then be unique).
- ``task``: the task on the matched folder; ``{workfile_task}`` is the work file's task name.

The first rule that matches and finds exactly one folder wins. Nothing matching means the work
file's own context. Folder and task lookups are passed in (integrations/ayon/context.py does them
against AYON), so this module is plain Python.
"""
import collections
import re

SCOPES = ("children", "siblings", "project")

# Where a context came from
WORKFILE = "workfile"   # the work file's own context (no rule matched)
NAMING = "naming"       # a naming rule
PICKED = "picked"       # chosen by the artist

PublishContext = collections.namedtuple("PublishContext", "folder_path task source message")


def search_root(scope, workfile_folder_path):
    """The folder path under which a scope looks, or "" for the whole project."""
    path = (workfile_folder_path or "").rstrip("/")
    if scope == "children":
        return path
    if scope == "siblings":
        return path.rsplit("/", 1)[0] if "/" in path.strip("/") else ""
    if scope == "project":
        return ""
    raise ValueError("Unknown publish context scope: %s" % scope)


def resolve(comp_name, settings, workfile_folder_path, workfile_task, find_folders, task_exists):
    """
    The publish context for a comp.

    :param settings: the ``publish_context`` setting.
    :param find_folders: ``find_folders(name, under)`` -> folder paths named ``name`` below the folder
        path ``under`` ("" for the whole project).
    :param task_exists: ``task_exists(folder_path, task_name)`` -> bool.
    :returns: PublishContext. ``message`` explains a fallback (shown on the row).
    """
    settings = settings or {}
    task_template = settings.get("task") or "{workfile_task}"
    for rule in settings.get("rules") or []:
        match = re.search(rule["pattern"], comp_name or "")
        if not match or not match.groupdict().get("folder"):
            continue
        name = match.group("folder")
        under = search_root(rule.get("scope", "children"), workfile_folder_path)
        found = sorted(set(find_folders(name, under)))
        if len(found) > 1:
            return PublishContext(workfile_folder_path, workfile_task, WORKFILE,
                                  "'%s' matches %d folders (%s); pick one" % (name, len(found), ", ".join(found)))
        if not found:
            continue
        task = task_template.replace("{workfile_task}", workfile_task or "")
        if not task_exists(found[0], task):
            return PublishContext(found[0], None, NAMING, "%s has no task '%s'; pick one" % (found[0], task))
        return PublishContext(found[0], task, NAMING, "")
    return PublishContext(workfile_folder_path, workfile_task, WORKFILE, "")
