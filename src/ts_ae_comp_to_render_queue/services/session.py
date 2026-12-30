"""
The session: the only object the window holds. It ties the host (After Effects), the settings and
the pipeline context (AYON) to the services, and keeps the latest snapshot.

Everything here is plain Python and safe on the GUI thread. The ``run_*`` methods only touch files
and AfterFX.com / Deadline, so the window may call them from a worker thread.

The pipeline context is any object with:
    ``template_data()``  template data for output paths (integrations/ayon/context.py)
    ``project_label``    the project name used in Deadline job names
    ``render_pool``      the project's default Deadline pool, or None
"""
import getpass
import logging
import os

from .. import output_paths
from ..host import base
from ..host.aftereffects import afterfx
from ..host.aftereffects.transports import AfterFXComTransport
from . import frame_ranges
from . import naming
from . import planner
from . import publish as publish_service
from .deadline import connection as deadline_connection
from .deadline import jobs as deadline_jobs
from .deadline import publish_job as deadline_publish
from .deadline import submit as deadline_submit
from .render_follower import RenderFollower

logger = logging.getLogger(__name__)

PROJECT_MANIFEST_JSX = os.path.join(afterfx.JSX_DIR, "generate_manifest_for_all_comps.jsx")
COMP_MANIFEST_JSX = os.path.join(afterfx.JSX_DIR, "generate_manifest_from_comps.jsx")
REMOVABLE_FINISHED = (base.DONE, base.USER_STOPPED)
# Last known Deadline states of render jobs that may still write their output files
BUSY_JOB_STATES = (deadline_jobs.QUEUED, deadline_jobs.RENDERING, deadline_jobs.UNKNOWN)


class SessionError(Exception):
    """Something the artist has to fix first (no project saved, nothing queued...)."""


class StaticContext(object):
    """A fixed pipeline context: tests, the demo, and running outside AYON."""

    def __init__(self, template_data, project_label="", render_pool=None):
        self._template_data = template_data
        self.project_label = project_label
        self.render_pool = render_pool

    def template_data(self):
        return self._template_data


class Session(object):
    def __init__(self, host, settings, context, script_transport=None, log=None, publisher=None):
        self.host = host
        self.settings = settings
        self.context = context
        # Publish settings and AYON lookups (integrations/ayon/publish.AyonPublisher), or None
        # without AYON. Publishing itself is a cookbook-publish job on Deadline.
        self.publisher = publisher
        self.log = log or logger
        self._script_transport = script_transport
        self._template_data = None
        self.snapshot = None

    # ------------------------------------------------------------------ reading

    def refresh(self):
        self.snapshot = self.host.snapshot()
        return self.snapshot

    def presets(self):
        """{preset name: preset .aep path}, in settings order."""
        return dict(self.settings.render_presets())

    def item(self, locator):
        return base.find_item((self.snapshot or self.refresh())["items"], locator)

    def template_data(self):
        if self._template_data is None:
            self._template_data = self.context.template_data()
        return self._template_data

    def path_for(self, item, preset_path, render_scene=False):
        """The output path (or render scene path) for a snapshot item."""
        return output_paths.build_output_path(
            self.settings.get("output_templates"), self.template_data(), preset_path,
            self.settings.get("render_preset_movie_formats") or [],
            (self.snapshot or {}).get("project", {}).get("name"),
            item["comp"]["name"], render_scene)

    def check_project(self):
        """Raise SessionError unless there's a saved project with something in the queue."""
        snapshot = self.refresh()
        if not snapshot["project"]["path"]:
            raise SessionError("Save the project before rendering.")
        if not snapshot["items"]:
            raise SessionError("Add some comps to the render queue first.")
        return snapshot

    # ------------------------------------------------------------------ queue changes

    def execute(self, ops, label):
        results = self.host.execute(ops, label=label) if ops else []
        self.refresh()
        return results

    def add_selected_comps(self):
        """
        Add the comps selected in After Effects' Project panel. A comp that already has an item that
        can still be changed is skipped (one item per comp: its publish settings are kept per comp,
        and reopening the window shouldn't pile up copies); one submitted to Deadline doesn't count.
        Returns how many were added.
        """
        snapshot = self.refresh()
        queued = set(i["compId"] for i in snapshot["items"]
                     if i["status"] in base.EDITABLE_STATUSES and not deadline_jobs.read_tag(i["comment"]))
        ops = [base.op(base.OP_ADD_COMP, "add:%s" % comp_id, compId=comp_id)
               for comp_id in snapshot["selectedCompIds"] if comp_id not in queued]
        results = self.execute(ops, "Add comps to the render queue")
        return sum(1 for r in results if r["status"] == base.OK)

    def apply(self, rows):
        """Apply the rows' templates, frame ranges and output paths. Returns [planner.RowResult]."""
        snapshot = self.refresh()
        plan = planner.plan_apply(snapshot, rows, self.presets(), self.path_for)
        for key, output in list(plan.outputs.items()):
            try:
                os.makedirs(os.path.dirname(output), exist_ok=True)
            except OSError as error:
                plan.errors[key] = "Can't create the output folder: %s" % error
        if plan.errors:
            # Drop the operations of rows refused since planning (output folders)
            plan.ops = [o for o in plan.ops if o["id"].split("|")[0] not in plan.errors]
            plan.rows = [(key, t) for key, t in plan.rows if key not in plan.errors]
        results = self.execute(plan.ops, "Apply render settings")
        return planner.results_by_row(plan, results)

    def set_included(self, locators, include):
        ops = [base.op(base.OP_SET_RENDER, "render:%d" % i, item=loc, render=bool(include))
               for i, loc in enumerate(locators)]
        return self.execute(ops, "Include in render" if include else "Leave out of render")

    def remove(self, locators):
        """Remove items from the render queue, and the publish settings of comps left with none."""
        comp_ids = set(loc["compId"] for loc in locators)
        ops = [base.op(base.OP_REMOVE, "remove:%d" % i, item=loc) for i, loc in enumerate(locators)]
        results = self.execute(ops, "Remove from the render queue")
        if self.publisher is not None:
            still_queued = set(i["compId"] for i in self.snapshot["items"])
            gone = sorted(comp_ids - still_queued)
            if gone:
                self.publisher.remove(gone)
        return results

    def requeue(self, locators):
        """
        Queue finished items again. An item submitted to Deadline (unqueued, with a job tag) is
        queued as it is; a rendered item is duplicated (After Effects can't render it again).
        """
        ops = []
        for i, locator in enumerate(locators):
            item = self.item(locator)
            if item is None:
                continue
            if deadline_jobs.read_tag(item["comment"]):
                ops.append(base.op(base.OP_SET_COMMENT, "tag:%d" % i, item=locator,
                                   comment=deadline_jobs.clear_tag(item["comment"])))
                ops.append(base.op(base.OP_SET_RENDER, "render:%d" % i, item=locator, render=True))
            else:
                ops.append(base.op(base.OP_DUPLICATE, "dup:%d" % i, item=locator, queue=True))
        return self.execute(ops, "Re-queue")

    def clear_finished(self, job_states=None):
        """
        Remove rendered and stopped items, and items whose Deadline job completed (failed ones stay).
        ``job_states``: the latest known {job id: state}, newer than the comment tags.
        """
        job_states = job_states or {}
        snapshot = self.refresh()
        ops = []
        for item in snapshot["items"]:
            remove = item["status"] in REMOVABLE_FINISHED
            tag = deadline_jobs.read_tag(item["comment"]) if item["status"] == base.UNQUEUED else None
            if tag:
                remove = job_states.get(tag[0], tag[1]) == deadline_jobs.COMPLETED
            if remove:
                ops.append(base.op(base.OP_REMOVE, "remove:%d" % item["index"], item=base.locator(item)))
        results = self.execute(ops, "Clear finished render queue items")
        return sum(1 for r in results if r["status"] == base.OK)

    def open_comp(self, comp_id):
        self.host.open_comp(comp_id)

    def save(self):
        return self.host.save()

    # ------------------------------------------------------------------ manifests

    def script_transport(self):
        """AfterFX.com for the manifest scripts: safe from the submission thread."""
        if self._script_transport is None:
            project = (self.snapshot or self.refresh())["project"]
            self._script_transport = AfterFXComTransport(
                ae_version=project.get("hostVersion"), afterfx_path=self.settings.get("afterfx_path"),
                timeout=self.settings.get("afterfx_timeout") or None, log=self.log)
        return self._script_transport

    @staticmethod
    def manifest_args(item, render_scene_path, comp_manifest):
        return {"scripts": [PROJECT_MANIFEST_JSX] + ([COMP_MANIFEST_JSX] if comp_manifest else []),
                "args": {"comps": [{"name": item["comp"]["name"], "id": item["comp"]["id"],
                                    "output_location": os.path.dirname(render_scene_path)}]}}

    def run_manifests(self, manifest_args, render_scene_path=None, log=None):
        """Generate the manifests next to the render scene. Safe in a worker thread."""
        transport = self.script_transport()
        for script in manifest_args["scripts"]:
            transport.run(script, manifest_args["args"], strict=True, log=log or self.log)

    # ------------------------------------------------------------------ local render

    def prepare_local_render(self, rows):
        """
        Check the project and work out the render scene of each included row; leave the others out
        of the render. Returns ``(jobs, errors)``: jobs to run with run_local_job (in a thread if
        you like), and {row key: message}.
        """
        snapshot = self.check_project()
        jobs, errors, leave_out = [], {}, []
        for row in rows:
            item = base.find_item(snapshot["items"], row["item"])
            if item is None:
                errors[row["key"]] = "The render queue item is gone; refresh the table"
                continue
            if not row.get("include") or item["status"] == base.NEEDS_OUTPUT:
                if item["status"] == base.QUEUED:
                    leave_out.append(base.locator(item))
                continue
            try:
                preset_path = self.presets().get(row.get("preset"))
                if not preset_path:
                    raise ValueError("Pick a render format")
                scene = self.path_for(item, preset_path, True)
                self.check_outputs_free(item, snapshot)
                job_name = "%s - %s - %s" % (self.context.project_label, snapshot["project"].get("name") or "",
                                             item["comp"]["name"])
                publish = self.publish_for(item, row, scene, snapshot, job_name, job_name, getpass.getuser())
            except (ValueError, output_paths.OutputPathError, SessionError) as error:
                errors[row["key"]] = str(error)
                continue
            jobs.append({"key": row["key"], "item": base.locator(item), "comp_name": item["comp"]["name"],
                         "project_path": snapshot["project"]["path"], "render_scene_path": scene,
                         "manifest_args": self.manifest_args(item, scene, comp_manifest=False),
                         "publish": publish})
        if leave_out:
            self.set_included(leave_out, False)
        return jobs, errors

    def run_local_job(self, job, log=None):
        """Manifests, then the render scene copy, for one row. Safe in a worker thread."""
        import shutil

        os.makedirs(os.path.dirname(job["render_scene_path"]), exist_ok=True)
        try:
            self.run_manifests(job["manifest_args"], job["render_scene_path"], log=log)
        except Exception as error:
            raise RuntimeError("Failed to generate the manifest for '%s': %s" % (job["comp_name"], error))
        try:
            shutil.copy(job["project_path"], job["render_scene_path"])
        except Exception as error:
            raise RuntimeError("Failed to create the render scene for '%s': %s" % (job["comp_name"], error))

    def follow_render(self, count_frames=True):
        """A RenderFollower for the queued (or rendering) items, keyed by locator."""
        snapshot = self.refresh()
        entries = []
        for item in snapshot["items"]:
            if item["status"] not in (base.QUEUED, base.RENDERING):
                continue
            comp = item["comp"]
            entries.append({"key": (item["index"], item["compId"]), "item": base.locator(item),
                            "outputs": [m["path"] for m in item["outputModules"] if m["path"]],
                            "expected": int(round(item["timeSpanDuration"] / comp["frameDuration"]))})
        return RenderFollower(entries, count_frames=count_frames)

    def start_render(self, show_window=True):
        self.host.start_render(show_window=show_window)

    # ------------------------------------------------------------------ Deadline

    def prepare_deadline(self, rows, deadline_settings):
        """
        Check the project and build a Deadline job for each included row. Returns ``(jobs, errors)``;
        jobs are plain data for run_deadline_job (in the submission thread).
        """
        snapshot = self.check_project()
        defaults = self.settings.get("deadline_defaults") or {}
        jobs, errors = [], {}
        for row in rows:
            if not row.get("include"):
                continue
            item = base.find_item(snapshot["items"], row["item"])
            try:
                if item is None:
                    raise deadline_submit.SubmitCheckError("The render queue item is gone; refresh the table")
                deadline_submit.check_item(item)
                preset_path = self.presets().get(row.get("preset"))
                if not preset_path:
                    raise deadline_submit.SubmitCheckError("Pick a render format")
                scene = self.path_for(item, preset_path, True)
                self.check_outputs_free(item, snapshot)
                job_attrs, plugin_attrs = deadline_submit.build_job(
                    item, snapshot["project"], deadline_settings, defaults, scene,
                    project_label=self.context.project_label,
                    pool_default=self.context.render_pool or "none",
                    movie_formats=defaults.get("movie_formats") or [])
                publish = None
                self.log.info("'%s': Publish ticked: %s, publishing available: %s", item["comp"]["name"],
                              row.get("publish"), self.publisher is not None)
                if self.publishes(row):
                    # The render job and its publish job (and CookBook's own jobs) share a batch
                    job_attrs.setdefault("BatchName", job_attrs["Name"])
                    publish = self.publish_for(item, row, scene, snapshot, job_attrs["Name"],
                                               job_attrs["BatchName"], job_attrs.get("UserName"))
                    self.log.info("'%s': publish file %s", item["comp"]["name"], publish["file"])
            except (ValueError, output_paths.OutputPathError, SessionError) as error:
                errors[row["key"]] = str(error)
                continue
            jobs.append({"key": row["key"], "item": base.locator(item), "comp_name": item["comp"]["name"],
                         "project_path": snapshot["project"]["path"], "render_scene_path": scene,
                         "manifest_args": self.manifest_args(item, scene, comp_manifest=True),
                         "job_attrs": job_attrs, "plugin_attrs": plugin_attrs, "publish": publish})
        return jobs, errors

    def deadline_connection(self):
        """How to reach the Deadline Web Service (host, port, TLS) from the settings."""
        return deadline_connection.connection_settings(self.settings)

    def run_deadline_job(self, job, progress=None, log=None):
        """
        Copy, manifests, submit for one job, then its publish job when it publishes. Safe in a
        worker thread. Returns the render job id.

        A publish job that fails to submit doesn't undo the render: its error is left in
        ``job["publish_error"]`` for the window to show.
        """
        log = log or self.log
        job_id = deadline_submit.run_job(
            job, lambda args, scene: self.run_manifests(args, scene, log=log),
            lambda job_attrs, plugin_attrs: deadline_submit.submit_job(
                self.deadline_connection(), job_attrs, plugin_attrs, log=log),
            progress=progress, log=log)
        if not job.get("publish"):
            log.info("'%s': no publish job (Publish not ticked)", job["comp_name"])
        else:
            if progress:
                progress("Submitting the publish…")
            try:
                job["publish_job_id"] = self.submit_publish(job["publish"], render_job_id=job_id, log=log)
            except Exception as error:
                log.error("Couldn't submit the publish job for '%s': %s", job["comp_name"], error)
                job["publish_error"] = str(error)
        return job_id

    # ------------------------------------------------------------------ publishing with CookBook

    def check_outputs_free(self, item, snapshot):
        """
        Raise SessionError when an unfinished Deadline job may still write this item's output
        files. Output paths carry no version, so a new render of a comp writes over the last one.
        """
        outputs = set(os.path.normcase(m["path"]) for m in item["outputModules"] if m["path"])
        for other in snapshot["items"]:
            if other is item or other["index"] == item["index"]:
                continue
            tag = deadline_jobs.read_tag(other["comment"])
            if not tag or tag[1] not in BUSY_JOB_STATES:
                continue
            if outputs & set(os.path.normcase(m["path"]) for m in other["outputModules"] if m["path"]):
                raise SessionError("Deadline job %s is still rendering to the same files; wait for it "
                                   "or remove it first" % tag[0])

    def publishes(self, row):
        """Whether a row is ticked to publish (and publishing is available)."""
        return self.publisher is not None and bool(row.get("publish"))

    def publish_for(self, item, row, render_scene_path, snapshot, render_job_name, batch_name, deadline_user):
        """
        What publishing one item needs once it's rendered, or None when the row doesn't publish:
        ``{"file", "data", "render_job_name", "batch_name", "deadline_user"}``.
        Raises SessionError when it can't publish (no folder or task).
        """
        if not self.publishes(row):
            return None
        context = self.publish_context(item, row)
        if not context.folder_path:
            raise SessionError("Pick where '%s' publishes to" % item["comp"]["name"])
        if not context.task:
            raise SessionError("Pick a task for '%s' to publish to" % item["comp"]["name"])
        spec = publish_service.publish_spec(item, row, context, self.publisher.default_product_type(),
                                            self.publisher.default_review())
        outputs = [m["path"] for m in item["outputModules"] if m["path"]]
        data = publish_service.publish_data(
            spec, self.context.project_label, outputs, frame_ranges.item_frames(item), render_scene_path,
            snapshot["project"]["path"], author=self.publisher.author())
        return {"file": publish_service.publish_file_path(render_scene_path), "data": data,
                "render_job_name": render_job_name, "batch_name": batch_name, "deadline_user": deadline_user}

    def submit_publish(self, publish, render_job_id=None, log=None):
        """
        Write the publish file and submit its cookbook-publish job. Safe in a worker thread.

        :param publish: from publish_for.
        :param render_job_id: the render job to wait for; None after a local render.
        :returns: the publish job id.
        """
        log = log or self.log
        config = (self.settings.get("publish") or {}).get("cookbook") or {}
        publish_service.write_publish_file(publish["file"], publish["data"])
        arguments = deadline_publish.publish_arguments(
            config, publish["data"]["project"], publish["file"], author=publish["data"].get("author"),
            deadline_user=publish.get("deadline_user"), batch_name=publish.get("batch_name"))
        job_attrs, plugin_attrs = deadline_publish.build_publish_job(
            config, publish["render_job_name"], publish["data"]["project"], arguments,
            render_job_id=render_job_id, batch_name=publish.get("batch_name"),
            environment=deadline_publish.farm_environment())
        if publish.get("deadline_user"):
            job_attrs["UserName"] = publish["deadline_user"]
        return deadline_submit.submit_job(self.deadline_connection(), job_attrs, plugin_attrs, log=log)

    def link_jobs(self, submitted):
        """
        After a submission: tag each item's comment with its job and leave it out of the queue, so
        Render Locally / Submit don't send it again. ``submitted``: [(locator, job id)].
        Not saved: After Effects asks to save before closing a changed project.
        """
        ops = []
        for i, (locator, job_id) in enumerate(submitted):
            item = self.item(locator)
            if item is None:
                continue
            ops.append(base.op(base.OP_SET_COMMENT, "tag:%d" % i, item=locator,
                               comment=deadline_jobs.write_tag(item["comment"], job_id, deadline_jobs.QUEUED)))
            ops.append(base.op(base.OP_SET_RENDER, "render:%d" % i, item=locator, render=False))
        return self.execute(ops, "Link Deadline jobs")

    def update_job_tags(self, job_states):
        """Write changed job states ({job id: state}) into the item comments."""
        ops = []
        for item in (self.snapshot or self.refresh())["items"]:
            tag = deadline_jobs.read_tag(item["comment"])
            if tag and tag[0] in job_states and tag[1] != job_states[tag[0]]:
                ops.append(base.op(base.OP_SET_COMMENT, "tag:%d" % item["index"], item=base.locator(item),
                                   comment=deadline_jobs.write_tag(item["comment"], tag[0], job_states[tag[0]])))
        return self.execute(ops, "Update Deadline job states")

    # ------------------------------------------------------------------ publish settings (AYON)

    @property
    def can_publish(self):
        return self.publisher is not None

    def product_types(self):
        """[(product type, label)] the creator offers; the first is the default."""
        return self.publisher.product_types() if self.publisher else []

    def default_publish(self):
        """Whether new items are ticked to publish (``publish.default_active`` setting)."""
        return bool((self.settings.get("publish") or {}).get("default_active", False))

    def instance_state(self):
        """{comp id: the current values of its AYON instance}."""
        return self.publisher.instance_state() if self.publisher else {}

    def folder_tasks(self, folder_path):
        return self.publisher.tasks(folder_path) if self.publisher else []

    def search_folders(self, text):
        return self.publisher.search_folders(text) if self.publisher else []

    def publish_context(self, item, row=None):
        """
        The publish context for an item: the one picked in the row, or else from the comp name
        (naming rules), or else the work file's (naming.PublishContext).
        """
        row = row or {}
        if row.get("context_source") == naming.PICKED and row.get("folder_path"):
            return naming.PublishContext(row["folder_path"], row.get("task"), naming.PICKED, "")
        if self.publisher is None:
            raise SessionError("Publishing needs AYON")
        return self.publisher.resolve_context(item["comp"]["name"])

    def sync_publish(self, rows):
        """
        Store each row's publish settings in the project (product type, variant, context,
        Publish tick, review). Returns ``{key: {"productName", "error", "context"}}``.
        """
        if self.publisher is None:
            raise SessionError("Publishing needs AYON")
        snapshot = self.snapshot or self.refresh()
        default_type = self.publisher.default_product_type()
        default_review = self.publisher.default_review()
        specs, contexts, results = [], {}, {}
        for row in rows:
            item = base.find_item(snapshot["items"], row["item"])
            if item is None:
                results[row["key"]] = {"productName": None, "context": None,
                                       "error": "The render queue item is gone; refresh the table"}
                continue
            contexts[row["key"]] = context = self.publish_context(item, row)
            specs.append(publish_service.publish_spec(item, row, context, default_type, default_review))
        for key, result in self.publisher.sync(specs).items():
            result = dict(result, context=contexts.get(key))
            if result["error"] is None and contexts.get(key) is not None and contexts[key].message:
                result["warning"] = contexts[key].message
            results[key] = result
        return results
