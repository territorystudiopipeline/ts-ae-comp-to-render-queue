"""
Deadline submissions: checks, job and plug-in info, and the DeadlineConnect request. No Qt.

``build_job`` works from a host snapshot item, so it never touches After Effects. ``run_job`` is
what the submission thread does for one prepared job: copy the render scene, generate manifests,
submit. The window shows its progress.
"""
import getpass
import logging
import ntpath
import os
import posixpath
import re
import shutil

from .. import frame_ranges
from . import connection as deadline_connection

logger = logging.getLogger(__name__)

COMP_NAME_RE = re.compile(r"^[a-zA-Z0-9_]+$")


class SubmitCheckError(ValueError):
    """The item can't be submitted (shown on the row, the rest carry on)."""


def check_item(item):
    """Raise SubmitCheckError when an item can't be submitted to Deadline."""
    name = item["comp"]["name"]
    if item["status"] != "QUEUED":
        raise SubmitCheckError("Skipped because comp '%s' is not queued (status %s)." % (name, item["status"]))
    if name != name.strip():
        raise SubmitCheckError("Comp name '%s' has spaces at the front or back. Skipping." % name)
    if not COMP_NAME_RE.match(name):
        raise SubmitCheckError("Comp name '%s' has special characters. Only letters, numbers, and "
                               "underscores are allowed. Skipping." % name)


def ae_version_for_plugin(host_version):
    """The After Effects version Deadline's plug-in wants: "26.0x15" -> "26.0"."""
    return ".".join(str(host_version or "").split("x")[0].split(".")[:2])


def output_attrs(output_paths):
    """
    The OutputDirectoryN / OutputFilenameN job info entries Deadline uses to show (and browse to) a
    job's output. AE frame tokens such as [####] become Deadline's ####.

    Deadline needs them as separate keys: deadlinecommand splits a full path given in
    OutputFilenameN, but the DeadlineConnect / Web Service submission doesn't.
    """
    attrs = {}
    index = 0
    for path in output_paths:
        if not path:
            continue
        path = str(path).replace("[#", "#").replace("#]", "#")
        path_module = ntpath if ("\\" in path or re.match(r"^[a-zA-Z]:", path)) else posixpath
        directory, file_name = path_module.split(path)
        if not directory or not file_name:
            logger.warning("Skipping output path without a folder or file name: %s", path)
            continue
        attrs["OutputDirectory%d" % index] = directory
        attrs["OutputFilename%d" % index] = file_name
        index += 1
    return attrs


def build_job(item, project, deadline_settings, defaults, render_file, project_label="",
              pool_default="none", movie_formats=(), user=None):
    """
    (job_attrs, plugin_attrs) for one render queue item.

    :param item: host snapshot item.
    :param project: the snapshot's "project" entry (name, hostVersion).
    :param deadline_settings: the Deadline panel's values (the window's get_deadline_settings()).
    :param defaults: the ``deadline_defaults`` setting.
    :param render_file: the render scene copy Deadline renders.
    :param project_label: the AYON project name (job name, batch name, default department).
    :param pool_default: the project's render pool (AYON project attribute).
    """
    settings = deadline_settings
    modules = item["outputModules"]
    last_module = modules[-1]
    output_file_path = last_module["path"] or ""
    output_file_name = os.path.basename(output_file_path)
    ae_project_name = project.get("name") or ""
    comp_name = item["comp"]["name"]
    job_name = "%s - %s - %s - %s" % (project_label, ae_project_name, comp_name, last_module["name"])
    frame_list = settings.get("frame_list", "")
    multi_machine = settings.get("multi_machine", False)
    is_movie = any(output_file_name.lower().endswith("." + ext.lower()) for ext in movie_formats)

    start_frame = end_frame = ""
    if settings.get("override_frame_list", False) or multi_machine:
        start_frame, end_frame = frame_ranges.item_frames(item)
        frame_list = "%d-%d" % (start_frame, end_frame)
        if settings.get("first_and_last", False) and not multi_machine:
            frame_list = "%d,%d,%s" % (start_frame, end_frame, frame_list)

    if multi_machine:
        job_name = "%s (multi-machine rendering %s)" % (job_name, frame_list)

    job_attrs = {
        "Plugin": "AfterEffects",
        "Name": job_name,
        "UserName": user or getpass.getuser(),
        "Comment": settings.get("comment", ""),
        "Department": settings.get("department", project_label or ""),
        "Group": settings.get("group", "ae"),
        "Pool": settings.get("pool", pool_default),
        "SecondaryPool": settings.get("secondary_pool", defaults["secondary_pool"]),
        "Priority": settings.get("priority", defaults["priority"]),
        "TaskTimeoutMinutes": settings.get("task_timeout_minutes", defaults["task_timeout_minutes"]),
        "LimitGroups": settings.get("limit_groups", ""),
        "ConcurrentTasks": settings.get("concurrent_tasks", defaults["concurrent_tasks"]),
        "LimitConcurrentTasksToNumberOfCpus": settings.get("limit_concurrent_tasks_to_number_cpus", "0"),
        "JobDependencies": settings.get("job_dependencies", ""),
        "OnJobComplete": settings.get("on_job_complete", "Nothing"),
        "FailureDetectionTaskErrors": settings.get("failure_detection_task_errors", 8),
        "FailureDetectionJobErrors": settings.get("failure_detection_job_errors", 20),
    }
    if settings.get("group_submissions", False):
        job_attrs["BatchName"] = "%s - %s" % (project_label, ae_project_name)
    if settings.get("submit_allow_list_as_deny_list", False):
        job_attrs["Blacklist"] = settings.get("machine_list", "")
    else:
        job_attrs["Whitelist"] = settings.get("machine_list", "")
    if settings.get("submit_suspended", False):
        job_attrs["InitialStatus"] = "Suspended"

    if not is_movie and multi_machine:
        job_attrs["Frames"] = "1-%d" % round(settings.get("multi_machine_tasks") or 0)
    else:
        job_attrs["Frames"] = frame_list

    job_attrs.update(output_attrs([m["path"] for m in modules]))

    if is_movie:
        job_attrs["MachineLimit"] = 1
        job_attrs["ChunkSize"] = 1000000
    elif multi_machine:
        job_attrs["MachineLimit"] = 0
        job_attrs["ChunkSize"] = 1
    else:
        job_attrs["MachineLimit"] = settings.get("machine_limit", 0)
        job_attrs["ChunkSize"] = settings.get("chunk_size", 15)
    if multi_machine:
        job_attrs["ExtraInfoKeyValue0"] = "FrameRangeOverride=%s" % frame_list

    plugin_attrs = {
        "SceneFile": render_file,
        "Comp": comp_name,
        "Version": ae_version_for_plugin(project.get("hostVersion")),
        "SubmittedFromVersion": project.get("hostVersion"),
        "IgnoreMissingLayerDependenciesErrors": settings.get("missing_layers", False),
        "IgnoreMissingEffectReferencesErrors": settings.get("missing_effects", False),
        "FailOnWarnings": settings.get("fail_on_warnings", False),
        "MultiProcess": settings.get("multi_process", False),
        "ContinueOnMissingFootage": settings.get("missing_footage", False),
    }
    if settings.get("include_output_path", False):
        # The AfterEffects plug-in passes this to aerender -output, so it must be the full output
        # file path (as the stock Deadline submitter writes it), not a folder.
        plugin_attrs["Output"] = output_file_path
    if multi_machine:
        plugin_attrs["MultiMachineMode"] = True
        plugin_attrs["MultiMachineStartFrame"] = start_frame
        plugin_attrs["MultiMachineEndFrame"] = end_frame
    else:
        min_file_size = settings.get("file_size", 0)
        delete_files_under_min_size = settings.get("delete_files", False)
        if settings.get("fail_on_missing_file", False):
            min_file_size = max(1, round(settings.get("file_size", 0)))
            delete_files_under_min_size = True
        plugin_attrs["MinFileSize"] = min_file_size
        plugin_attrs["DeleteFilesUnderMinSize"] = delete_files_under_min_size
        if settings.get("include_output_path", False):
            plugin_attrs["LocalRendering"] = settings.get("local_rendering", False)

    plugin_attrs["OverrideFailOnExistingAEProcess"] = settings.get("override_fail_on_existing_ae_process", False)
    plugin_attrs["FailOnExistingAEProcess"] = settings.get("fail_on_existing_ae_process", False)
    plugin_attrs["MemoryManagement"] = settings.get("memory_management", False)
    plugin_attrs["ImageCachePercentage"] = round(settings.get("image_cache_percentage") or 0)
    plugin_attrs["MaxMemoryPercentage"] = round(settings.get("max_memory_percentage") or 0)
    return job_attrs, plugin_attrs


def submit_job(connection, job_attrs, plugin_attrs, log=None):
    """
    Submit one job through DeadlineConnect (the Web Service). Safe in any thread.

    :param connection: from connection.connection_settings() (host, port, TLS).
    :returns: the new job ID.
    :raises Exception: if Deadline didn't return a job.
    """
    log = log or logger
    deadline = deadline_connection.connect(connection)
    job = deadline.Jobs.SubmitJob(job_attrs, plugin_attrs)
    log.info("Deadline submission results: %s", job)
    if isinstance(job, dict) and "_id" in job:
        log.info("Submitted Job ID: %s", job["_id"])
        return job["_id"]
    # DeadlineConnect returns the error text (connection refused, 401...) as a string. It
    # returns None when it couldn't connect at all, e.g. an untrusted certificate.
    if job is None:
        job = ("no reply. Check the Web Service's certificate (deadline_ca_cert) and that this "
               "machine can reach it.")
    raise Exception("Deadline submission error (%s): %s"
                    % (deadline_connection.describe(connection), job))


def run_job(job, run_manifests, submit, progress=None, log=None):
    """
    What the submission thread does for one prepared job: copy the render scene, generate the
    manifests, submit. Safe in a worker thread (no After Effects objects, no widgets).

    :param job: a prepared job from Session.prepare_deadline (project_path, render_scene_path,
        manifest_args, job_attrs, plugin_attrs, comp_name).
    :param run_manifests: ``run_manifests(manifest_args, render_scene_path)``.
    :param submit: ``submit(job_attrs, plugin_attrs)`` -> job id.
    :param progress: ``progress(message)`` for the row's status.
    :returns: the Deadline job id.
    :raises Exception: with a message naming the step that failed.
    """
    progress = progress or (lambda message: None)
    name = job["comp_name"]
    try:
        progress("Copying render scene…")
        os.makedirs(os.path.dirname(job["render_scene_path"]), exist_ok=True)
        shutil.copy(job["project_path"], job["render_scene_path"])
    except Exception as error:
        raise RuntimeError("Failed to create render scene backup for comp '%s': %s" % (name, error))
    try:
        progress("Manifests in AE…")
        run_manifests(job["manifest_args"], job["render_scene_path"])
    except Exception as error:
        raise RuntimeError("Failed to generate manifest file for comp '%s': %s" % (name, error))
    try:
        progress("Submitting…")
        return submit(job["job_attrs"], job["plugin_attrs"])
    except Exception as error:
        raise RuntimeError("Failed to submit comp '%s' to Deadline: %s" % (name, error))
