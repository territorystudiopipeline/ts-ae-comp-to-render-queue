"""
The publish context of a render queue item, worked out from its comp name.

Renders always go to the work file's context (output_paths); only publishing goes to the item's own
context. Comps are usually named after the folder they're for (``sq010_sh010_comp`` for the shot
``sq010_sh010``, ``heroA_turntable`` for the asset ``heroA``), and each item publishes there. The
rules come from the ``publish.naming`` setting::

    {"rules": [{"match": "prefix", "scope": "project",
                "folder_types": ["Shot", "Sequence", "Asset", "MasterAsset"]}],
     "task": "{workfile_task}"}

Rule kinds:

- ``prefix``: the longest leading part of the comp name, split at ``_``, that is the name of a
  folder (``sq010_sh010_comp`` tries ``sq010_sh010_comp``, ``sq010_sh010``, ``sq010``).
- ``regex``: ``pattern`` with a ``folder`` group, the folder name to look for.

``scope``: where folders are looked for: ``children`` (under the work file's folder), ``siblings``
(under its parent) or ``project``. ``folder_types`` limits the folder types (empty: any).
``task``: the task on the matched folder; ``{workfile_task}`` is the work file's task name. A folder
without that task gets no task (the artist picks one).

The first rule that finds exactly one folder wins. A name found in several places is reported, not
guessed. Nothing found: the work file's own context. Lookups are passed in
(integrations/ayon/publish.py asks AYON), so this module is plain Python.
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


def prefixes(comp_name):
    """The comp name's leading parts, longest first: "a_b_c" -> ["a_b_c", "a_b", "a"]."""
    parts = [p for p in (comp_name or "").split("_")]
    return ["_".join(parts[:n]) for n in range(len(parts), 0, -1) if parts[n - 1]]


def candidate_names(rule, comp_name):
    """The folder names a rule looks for, in order of preference."""
    kind = rule.get("match", "regex" if rule.get("pattern") else "prefix")
    if kind == "prefix":
        return prefixes(comp_name)
    if kind == "regex":
        match = re.search(rule["pattern"], comp_name or "")
        name = match.groupdict().get("folder") if match else None
        return [name] if name else []
    raise ValueError("Unknown naming rule: %s" % kind)


def resolve(comp_name, settings, workfile_folder_path, workfile_task, find_folders, task_exists):
    """
    The publish context for a comp.

    :param settings: the ``publish.naming`` setting.
    :param find_folders: ``find_folders(names, under, folder_types)`` -> ``{name: [folder paths]}``
        for the folders named any of ``names`` below the folder path ``under`` ("" = the whole
        project), of the given types (empty = any).
    :param task_exists: ``task_exists(folder_path, task_name)`` -> bool.
    :returns: PublishContext. ``message`` explains a fallback or a missing task (shown on the row).
    """
    settings = settings or {}
    task_template = settings.get("task") or "{workfile_task}"
    for rule in settings.get("rules") or []:
        names = candidate_names(rule, comp_name)
        if not names:
            continue
        under = search_root(rule.get("scope", "project"), workfile_folder_path)
        found = find_folders(names, under, rule.get("folder_types") or [])
        for name in names:  # longest / preferred first
            paths = sorted(set(found.get(name) or []))
            if len(paths) > 1:
                return PublishContext(workfile_folder_path, workfile_task, WORKFILE,
                                      "'%s' is the name of %d folders (%s); pick one"
                                      % (name, len(paths), ", ".join(paths)))
            if paths:
                task = task_template.replace("{workfile_task}", workfile_task or "")
                if not task_exists(paths[0], task):
                    return PublishContext(paths[0], None, NAMING, "%s has no task '%s'; pick one" % (paths[0], task))
                return PublishContext(paths[0], task, NAMING, "")
    return PublishContext(workfile_folder_path, workfile_task, WORKFILE, "")
