"""The Deadline job that publishes a render with headless CookBook. No Qt, no AYON.

It's the same job the Nuke Render Submitter sends (ts_nuke_utils ``core/output/submit.py``): a
CommandLine job that runs ``cookbook-publish`` through cmd.exe on a Worker. The job and plug-in
info come from the ``publish.cookbook`` setting, with these placeholders filled in:

- ``__JOB_NAME__``: the render job's name plus " - Publish";
- ``__DEPARTMENT__``: the AYON project;
- ``__ARGUMENTS__``: the cmd.exe arguments (publish_arguments).

The Workers have their own AYON login (AYON_SERVER_URL and AYON_API_KEY), so the job gets this
session's environment without AYON's own variables and folders (farm_environment).
"""
import os
import subprocess

# AYON variables passed on to farm jobs: they only describe the context. The others (the login,
# the launcher) are left out so farm jobs don't start AYON.
AYON_CONTEXT_KEYS = {"AYON_PROJECT_NAME", "AYON_FOLDER_PATH", "AYON_TASK_NAME"}

# Variables a Worker sets for itself.
SKIP_ENV_KEYS = {
    "TMP", "TEMP",
    "USERNAME", "USERDOMAIN", "USERDOMAIN_ROAMINGPROFILE", "USERPROFILE",
    "HOME", "HOMEDRIVE", "HOMEPATH", "HOMESHARE", "APPDATA", "LOCALAPPDATA",
    "ONEDRIVE", "ONEDRIVECOMMERCIAL", "ONEDRIVECONSUMER", "LOGONSERVER", "SESSIONNAME",
    "COMPUTERNAME", "NUMBER_OF_PROCESSORS", "PROCESSOR_ARCHITECTURE",
    "PROCESSOR_IDENTIFIER", "PROCESSOR_LEVEL", "PROCESSOR_REVISION", "OS",
    "SYSTEMDRIVE", "SYSTEMROOT", "WINDIR", "COMSPEC", "PATHEXT", "PSMODULEPATH",
    "PROGRAMDATA", "ALLUSERSPROFILE", "PUBLIC", "DRIVERDATA",
    "PROGRAMFILES", "PROGRAMFILES(X86)", "PROGRAMW6432",
    "COMMONPROGRAMFILES", "COMMONPROGRAMFILES(X86)", "COMMONPROGRAMW6432",
    "DEADLINE_PATH",
}

# Folders with Deadline's standalone Python API are passed in this variable instead of
# PYTHONPATH: on PYTHONPATH they hide Deadline's own "Deadline" module and the job's plug-in fails
# to start. cookbook-publish adds them back to its import path.
DEADLINE_API_PATH_KEY = "TS_DEADLINE_API_PATH"

AYON_DIRECTORY_KEYS = ("AYON_ROOT", "AYON_LAUNCHER_STORAGE_DIR", "AYON_LAUNCHER_LOCAL_DIR", "AYON_ADDONS_DIR")


def _normalise_path(path):
    return os.path.normcase(os.path.normpath(path))


def ayon_directories(environ):
    """The folders of the AYON Launcher and its addons.

    Args:
        environ (dict): The environment, e.g. ``os.environ``.

    Returns:
        list of str: The normalised folder paths.
    """
    directories = [environ[key] for key in AYON_DIRECTORY_KEYS if environ.get(key)]
    if environ.get("AYON_EXECUTABLE"):
        directories.append(os.path.dirname(environ["AYON_EXECUTABLE"]))
    return [_normalise_path(directory) for directory in directories]


def is_in_directories(path, directories):
    """Whether a path is one of the folders, or inside one.

    Args:
        path (str): The path.
        directories (list of str): From ayon_directories.

    Returns:
        bool: True if it is.
    """
    path = _normalise_path(path)
    return any(path == directory or path.startswith(directory + os.sep) for directory in directories)


def has_deadline_package(path):
    """Whether a folder holds a Python package called "Deadline" (Deadline's standalone API).

    Args:
        path (str): A PYTHONPATH folder.

    Returns:
        bool: True if it does.
    """
    return os.path.isdir(os.path.join(path, "Deadline"))


def farm_environment(environ=None):
    """The environment for the publish job: this session's, without AYON.

    Args:
        environ (dict): The environment. Defaults to ``os.environ``.

    Returns:
        dict: The variables to set on the job.
    """
    environ = os.environ if environ is None else environ
    directories = ayon_directories(environ)
    environment = {}
    for key, value in environ.items():
        upper = key.upper()
        if upper in SKIP_ENV_KEYS:
            continue
        if upper.startswith("AYON_") and upper not in AYON_CONTEXT_KEYS:
            continue
        entries = value.split(os.pathsep)
        kept = [entry for entry in entries if not (entry and is_in_directories(entry, directories))]
        if upper == "PYTHONPATH":
            api_paths = [entry for entry in kept if entry and has_deadline_package(entry)]
            kept = [entry for entry in kept if entry not in api_paths]
            if api_paths:
                environment[DEADLINE_API_PATH_KEY] = os.pathsep.join(api_paths)
        if len(kept) < len(entries) and not any(kept):
            continue  # every entry was an AYON folder
        environment[key] = os.pathsep.join(kept)
    return environment


def publish_arguments(config, project_name, publish_file, author=None, deadline_user=None, batch_name=None):
    """The cmd.exe arguments that run cookbook-publish on one publish file.

    Args:
        config (dict): The ``publish.cookbook`` setting.
        project_name (str): The AYON project.
        publish_file (str): The item's publish file (services/publish.py).
        author (str): The AYON user to publish as, or None for the farm's user.
        deadline_user (str): The Deadline user for the jobs CookBook submits, or None.
        batch_name (str): The Deadline batch to put CookBook's jobs in, or None.

    Returns:
        str: The arguments, quoted for cmd.exe.
    """
    arguments = ["/c", config.get("command", "cookbook-publish.bat"),
                 "--project", project_name,
                 "--recipe", config.get("recipe", "ae_render"),
                 "--collect", publish_file]
    if config.get("strict", True):
        arguments.append("--strict")
    if config.get("overwrite", False):
        arguments.append("--overwrite")
    if author:
        arguments.extend(["--author", author])
    if deadline_user:
        arguments.extend(["--deadline-user", deadline_user])
    if batch_name:
        arguments.extend(["--batch-name", batch_name])
    return subprocess.list2cmdline(arguments)


def _fill(value, mapping):
    if isinstance(value, str):
        for placeholder, text in mapping.items():
            value = value.replace(placeholder, text)
    return value


def build_publish_job(config, render_job_name, project_name, arguments, render_job_id=None,
                      batch_name=None, environment=None):
    """The (job_attrs, plugin_attrs) of a publish job.

    Args:
        config (dict): The ``publish.cookbook`` setting.
        render_job_name (str): The render job's name; the publish job adds " - Publish".
        project_name (str): The AYON project (the department).
        arguments (str): From publish_arguments.
        render_job_id (str): The render job to wait for, or None (a local render, already done).
        batch_name (str): The Deadline batch, shared with the render job, or None.
        environment (dict): From farm_environment, or None for none.

    Returns:
        tuple: (job_attrs, plugin_attrs) for submit.submit_job.
    """
    mapping = {"__JOB_NAME__": "%s - Publish" % render_job_name,
               "__DEPARTMENT__": project_name or "",
               "__ARGUMENTS__": arguments}
    job_attrs = dict((key, _fill(value, mapping)) for key, value in (config.get("job") or {}).items())
    plugin_attrs = dict((key, _fill(value, mapping)) for key, value in (config.get("plugin") or {}).items())
    if render_job_id:
        job_attrs["JobDependencies"] = render_job_id
    if batch_name:
        job_attrs["BatchName"] = batch_name
    for index, (key, value) in enumerate(sorted((environment or {}).items())):
        job_attrs["EnvironmentKeyValue%d" % index] = "%s=%s" % (key, value)
    return job_attrs, plugin_attrs
