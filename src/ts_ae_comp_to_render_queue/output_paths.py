"""
Render output paths, replacing the Toolkit templates (``ae_<entity>_work_*_render`` and
``ae_<entity>_work_*render_scene`` in ts-config-default2).

In Toolkit every render template ended the same way and only the render root changed with the
entity type (``@shot_aftereffects_render_root`` and so on). Here that becomes:

- ``render_root_profiles``: the render root for the current AYON folder, picked by folder type
  (first match wins, an empty ``folder_types`` list matches every type).
- ``project_render_root``: the render root when the context has no folder (Toolkit's project
  environment, the ``artists/{User}`` area).
- three path templates that use ``{render_root}``: movies, image sequences and the render scene
  (the project copy the render is made from).

Templates are Python format strings filled with AYON template data (``{root[work]}``,
``{project[name]}``, ``{folder[path]}``, ``{user[name]}`` ...) plus ``name``, ``version``, ``ext``,
``ae_comp_name`` and ``frame``. ``name`` is the task name plus the work file's comment (see
work_name).

Output files are always named after the comp, and carry no version: CookBook reads the comp name
from the file name, and each product gets the next AYON version when it's published
(``follow_workfile_version`` is off in the studio settings). ``version`` (the work file's) is
still filled in, for site overrides that want it.

Plain Python: the AYON template data comes from integrations/ayon/context.py.
"""
import os
import re
import string


class OutputPathError(Exception):
    """An output path can't be built (unexpected work file name, missing template key ...)."""


# (is movie, render scene) -> template setting
TEMPLATE_KEYS = {
    (True, True): "render_scene",
    (True, False): "mov_render",
    (False, True): "render_scene",
    (False, False): "seq_render",
}


def preset_extension(preset_path):
    """The output extension a preset file stands for: ``mov_prores422_RGB.aep`` -> ``mov``."""
    return os.path.basename(preset_path).split("_")[0]


def is_movie_preset(preset_path, movie_formats):
    file_name = os.path.basename(preset_path)
    return any(file_name.startswith(fmt) for fmt in movie_formats)


def template_key(preset_path, movie_formats, render_scene):
    """Which of the three path templates applies."""
    return TEMPLATE_KEYS[(is_movie_preset(preset_path, movie_formats), bool(render_scene))]


def parse_workfile_name(file_name, regex):
    """
    The groups the ``workfile_regex`` setting reads from the work file name: ``version`` (an int)
    always, and ``name`` / ``comment`` when the pattern has them and they matched.

    AYON names work files ``{folder[name]}_{task[name]}_v###<_{comment}>.aep`` (anatomy ``work``
    template ``default``), so the default pattern only reads the version and the comment, and the
    work name comes from the task (see work_name). A Toolkit-style pattern with a ``name`` group
    still works.
    """
    match = re.match(regex, file_name or "")
    if not match:
        raise OutputPathError(
            "Couldn't read the version from the project file name '%s'. "
            "Save the project as a work file first." % file_name)
    groups = dict((key, value) for key, value in match.groupdict().items() if value)
    groups["version"] = int(match.group("version"))
    return groups


def work_name(parsed, template_data):
    """
    ``{name}`` in the path templates: the name the pattern read, or else the task name, with the
    work file's comment when there is one ("comp", "comp_cleanup"), so work files with different
    comments render to different folders.
    """
    if parsed.get("name"):
        return parsed["name"]
    task = (template_data.get("task") or {}).get("name") if isinstance(template_data.get("task"), dict) else None
    if not task:
        raise OutputPathError("The current context has no task, so the render folder name is unknown.")
    return "%s_%s" % (task, parsed["comment"]) if parsed.get("comment") else task


def _format(template, data, setting_name):
    try:
        return string.Formatter().vformat(template, (), data)
    except KeyError as error:
        raise OutputPathError(
            "The '%s' template needs %s, which the current context doesn't have." % (setting_name, error))
    except (IndexError, ValueError, TypeError) as error:
        raise OutputPathError("The '%s' template can't be filled: %s" % (setting_name, error))


def render_root(templates, template_data):
    """The render root for the context in ``template_data``."""
    folder = template_data.get("folder")
    if not folder:
        return _format(templates["project_render_root"], template_data, "project_render_root")

    folder_type = (folder.get("type") or "").lower()
    for profile in templates.get("render_root_profiles", []):
        types = [value.lower() for value in profile.get("folder_types", [])]
        if not types or folder_type in types:
            return _format(profile["render_root"], template_data, "render_root_profiles")
    raise OutputPathError("No render root is set for folder type '%s'." % folder.get("type"))


def build_output_path(templates, template_data, preset_path, movie_formats, workfile_name,
                      comp_name, render_scene):
    """
    The render output path (or render scene ``.aep`` path) for one render queue item.

    :param dict templates: The ``output_templates`` setting.
    :param dict template_data: AYON template data for the current context (integrations/ayon/context.py).
    :param str preset_path: The output module preset ``.aep``; its file name gives the extension.
    :param list movie_formats: ``render_preset_movie_formats``; other presets render image sequences.
    :param str workfile_name: The After Effects project file name.
    :param str comp_name: The comp's name: the output files are named after it.
    :param bool render_scene: Return the render scene ``.aep`` path instead of the output path.
    """
    key = template_key(preset_path, movie_formats, render_scene)
    parsed = parse_workfile_name(workfile_name, templates["workfile_regex"])
    name, version = work_name(parsed, template_data), parsed["version"]

    data = dict(template_data)
    data.update({
        "name": name,
        "version": version,
        "ext": preset_extension(preset_path),
        "ae_comp_name": comp_name,
        "frame": templates.get("sequence_frame_token", "[####]"),
    })
    data["render_root"] = render_root(templates, data)
    return os.path.normpath(_format(templates[key], data, key))
