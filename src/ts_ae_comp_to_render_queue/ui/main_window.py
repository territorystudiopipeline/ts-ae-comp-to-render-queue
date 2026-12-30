# Copyright (c) 2026 Territory Studio
"""
The render queue window.

It only talks to After Effects, Deadline and the file system through the session
(services/session.py): rows keep a row key, and each key maps to the item's latest snapshot and
locator, never to a live After Effects object. Work that takes a while (render scenes, manifests,
Deadline submission) runs on worker threads through the session's ``run_*`` methods.
"""
import logging
import os
import re
import subprocess
import time
import traceback

from qtpy import QtCore, QtGui, QtWidgets

from .. import logs
from ..host import base
from ..services import frame_ranges
from ..services import naming
from ..services.render_follower import RenderFollower
from ..services.session import SessionError
from . import deadline_monitor
from . import render_monitor
from .context_picker import ContextPicker
from .layout import Ui_Dialog, ItemSelectionDialog, ElidedLabel
from .theme import StatusTag, build_stylesheet

logger = logging.getLogger(__name__)

STATUS_TITLES = {"done": "Done", "stopped": "Stopped", "failed": "Failed"}



class AppDialog(QtWidgets.QWidget):
    """
    The render queue window. Build it with a session (services/session.py).
    """
    CUSTOM_TEXT = frame_ranges.LABELS[frame_ranges.CUSTOM]
    COMP_TEXT = frame_ranges.LABELS[frame_ranges.COMP]
    WORK_AREA_TEXT = frame_ranges.LABELS[frame_ranges.WORK_AREA]
    SINGLE_FRAME_TEXT = frame_ranges.LABELS[frame_ranges.SINGLE]
    MODES_BY_LABEL = dict((label, mode) for mode, label in frame_ranges.LABELS.items())
    # The Include check box, then the publishing columns
    COL_INCLUDE = 5
    # Saved column widths. Renamed when the columns change, so old widths aren't restored
    # onto different columns (v2: Use Comp Name removed).
    HEADER_STATE_KEY = "table_header_v2"
    COL_PUBLISH, COL_PRODUCT, COL_VARIANT, COL_CONTEXT, COL_TASK = 6, 7, 8, 9, 10
    PUBLISH_COLUMNS = (6, 7, 8, 9, 10)
    WIDGET_COLUMNS = (2, 3, 4, 7, 8, 9, 10)

    def __init__(self, session, parent=None):
        """
        :param session: services.session.Session, already pointed at the After Effects project.
        """
        QtWidgets.QWidget.__init__(self, parent)

        self.ui = Ui_Dialog()
        self.ui.setupUi(self)

        self.session = session
        settings = session.settings
        snapshot = session.snapshot or session.refresh()
        self.ae_version = snapshot["project"].get("hostVersion") or ""
        self.project_name = session.context.project_label
        logger.info("Render queue window: project %s, After Effects %s", self.project_name, self.ae_version)

        self.first_frame = settings.get("default_first_frame")
        self.last_frame = settings.get("default_last_frame")
        self.deadline_defaults = settings.get("deadline_defaults")
        self.qsettings_ignore_list = settings.get("qsettings_ignore_list") or []
        self.render_preset_movie_formats = settings.get("render_preset_movie_formats")

        # Rows: row key -> the item's latest snapshot (see row_item / row_locator)
        self._items_by_key = {}
        # Publishing: row key -> {"folder_path", "task", "source", "message"}; comp id -> stored
        # publish settings
        self._row_contexts = {}
        self._instance_state = {}
        # Local renders to publish: row key -> session.publish_for(...), and the keys of those
        # rendered, sent to Deadline when the render ends
        self._local_publishes = {}
        self._rendered_publishes = []
        self._folder_tasks = {}

        # Background work tracking (see is_busy / closeEvent)
        self._busy_count = 0
        self._submit_thread = None
        self._submit_worker = None
        self._submission_prep_errors = ""
        # Logger for worker threads; records are handed to the GUI thread (see GuiThreadLogRelay)
        self.thread_log = GuiThreadLogRelay(logger, parent=self)

        # Deadline variables
        self.ae_default_pool = session.context.render_pool or "none"
        self.deadline_settings_initialized = False

        self.populate_presets()

        # Flags for multi-row propagation behavior.
        self._is_propagating_table_edit = False
        self._active_combo_selection_rows = []

        # Finished render queue items are listed read-only, hidden unless Show finished is ticked
        # (rows that finish while the window is open stay visible). Rows get a key so a local
        # render can update them by key rather than by row number.
        self._row_key_counter = 0
        self._session_finished = set()   # (comp id, output path) of items finished in this window
        self._render_monitor = None
        # Deadline jobs of submitted items (job ID in the item's comment, see deadline_monitor)
        self._deadline_monitor = None
        self._farm_jobs = {}             # job ID -> latest info from Deadline
        self._farm_done_this_session = set()
        self._submitted_jobs = []        # (row key, job ID) from the running submission
        self._pending_tags = {}          # job ID -> state to write into the item comment
        self._tag_timer = QtCore.QTimer(self)
        self._tag_timer.setSingleShot(True)
        self._tag_timer.timeout.connect(self.flush_job_tags)
        self._last_deadline_error = None
        self._hint_text = self.ui.hintLabel.text()
        self._hint_timer = QtCore.QTimer(self)
        self._hint_timer.setSingleShot(True)
        self._hint_timer.timeout.connect(lambda: self.ui.hintLabel.setText(self._hint_text))

        # Look: ts_qt_utils stylesheet (if available), summary tags, Deadline summary
        self._summary_tags = {}
        self._qss = ""
        self.apply_theme()
        self.ui.set_scene_text(self.get_scene_description())
        self.build_summary_tags()
        self._deadline_summary = StatusTag(framed=True)
        self.ui.deadlinePanel.add_header_widget(self._deadline_summary)
        self.ui.compTableWidget.viewport().installEventFilter(self)
        self.logPanel = self.add_log_panel()

        # Deadline pools/groups load in the background so opening the panel doesn't stall
        self._deadline_fetch_thread = None
        self._deadline_fetch_result = None

        self.connect_signals_and_slots()

        # Add the comps selected in the Project panel, then list the render queue
        self.create_render_queue_items()

        # Window size and column widths from last time
        self.resize(1180, 680)
        self.restore_ui_state()

        self.update_deadline_summary()
        self.start_deadline_list_fetch()

    def set_deadline_defaults(self):
        """
            Populate and Set the deadline defaults from the project config settings
        """

        self.ui.deadline_pool.setCurrentText(self.ae_default_pool)
        self.ui.deadline_secondary_pool.setCurrentText(self.deadline_defaults["secondary_pool"])
        self.ui.deadline_group.setCurrentText(self.deadline_defaults["group"])
        self.ui.deadline_frame_list.setText("%d - %d" % (self.first_frame, self.last_frame))
        self.ui.deadline_frames_per_task.setText(str(self.deadline_defaults["frames_per_task"]))
        self.ui.deadline_machine_limit.setText(str(self.deadline_defaults["machine_limit"]))
        self.ui.deadline_priority.setText(str(self.deadline_defaults["priority"]))
        self.ui.deadline_concurrent_tasks.setText(str(self.deadline_defaults["concurrent_tasks"]))
        self.ui.deadline_task_timeout.setText(str(self.deadline_defaults["task_timeout_minutes"]))

    def get_scene_name(self, sanitize=False):
        """
            The After Effects project file name ("" when unsaved). sanitize: without the extension
            and _v### (the key the Deadline panel settings are saved under).
        """
        scene_name = (self.session.snapshot or {}).get("project", {}).get("name") or ""
        if not sanitize:
            return scene_name
        return re.sub(r"_v\d{3}$", "", os.path.splitext(scene_name)[0])


    # Table rows mirror the After Effects render queue, in order:
    #   - QUEUED / NEEDS_OUTPUT / UNQUEUED items are editable rows (Include = the item's render flag)
    #   - everything else (done, stopped, failed, rendering) is a read-only "finished" row,
    #     hidden unless Show finished is ticked
    ROW_FINISHED_ROLE = QtCore.Qt.UserRole + 1   # FINISHED / FINISHED_THIS_SESSION (ints: Qt keeps
    ROW_FINISHED = 1                               # an item's first data type for a role, so a bool
    ROW_FINISHED_THIS_SESSION = 2                  # can't later become a string)
    ROW_FARM = 3                                   # submitted, the Deadline job isn't complete yet
    ROW_JOB_ROLE = QtCore.Qt.UserRole + 3          # Deadline job ID of a farm row
    ROW_KEY_ROLE = QtCore.Qt.UserRole + 2

    def create_table_entries(self):
        """
            Rebuild the table from the After Effects render queue.
        """
        self.ui.compTableWidget.setRowCount(0)
        self.ui.compTableWidget.clearSpans()
        self._items_by_key = {}
        self._row_contexts = {}
        self._folder_tasks = {}
        for column in self.PUBLISH_COLUMNS:
            self.ui.compTableWidget.setColumnHidden(column, not self.session.can_publish)
        if self.session.can_publish:
            try:
                self._instance_state = self.session.instance_state()
            except Exception as e:
                logger.warning("Could not read the stored publish settings: %s", e)
                self._instance_state = {}

        try:
            snapshot = self.session.refresh()
        except base.HostError as e:
            logger.error("Could not read the render queue: %s", e)
            self.update_empty_state("Can't read the After Effects render queue:\n\n%s" % e)
            return

        for item in snapshot["items"]:
            tag = None
            if item["status"] == base.UNQUEUED:
                # Unqueued after a Deadline submission: the comment holds the job
                tag = deadline_monitor.read_tag(item["comment"])
            if tag:
                self.add_farm_row(item, *tag)
            elif item["status"] in base.EDITABLE_STATUSES:
                self.add_table_row(item)
            else:
                self.add_finished_row(item, item["status"])
                if self._finished_key(item) in self._session_finished:
                    self._set_row_session_finished(self.ui.compTableWidget.rowCount() - 1)

        self.apply_finished_filter()
        self.update_empty_state()
        self.refresh_summary()
        self.sync_deadline_monitor()

        # Opened (or refreshed) while After Effects is rendering: follow that render too
        if snapshot["items"] and self._render_monitor is None and snapshot["rendering"]:
            self.start_render_monitor(already_rendering=True)

    # ---------------------------------------------------------------- row data

    def _new_row(self, item):
        """Insert a row for a snapshot item; returns (row, comp name cell)."""
        table = self.ui.compTableWidget
        row = table.rowCount()
        table.insertRow(row)
        key = self._next_row_key()
        self._items_by_key[key] = item
        comp_name = QtWidgets.QTableWidgetItem(item["comp"]["name"])
        comp_name.setFlags(comp_name.flags() & ~QtCore.Qt.ItemIsEditable)
        comp_name.setData(self.ROW_KEY_ROLE, key)
        table.setItem(row, 0, comp_name)
        return row, comp_name

    def row_item(self, row):
        """The snapshot of a row's render queue item, or None."""
        return self._items_by_key.get(self.row_key(row))

    def row_locator(self, row):
        item = self.row_item(row)
        return base.locator(item) if item is not None else None

    @staticmethod
    def _finished_key(item):
        paths = [m["path"] for m in item["outputModules"] if m["path"]]
        return item["compId"], paths[0] if paths else None

    def add_log_panel(self):
        """
            Add the collapsible log panel (ts_qt_utils' LoggerWidget) under the Deadline settings.
            It shows the tool's INFO, warning and error messages, and opens on warnings.

            Returns:
                LoggerWidget: The panel, or None without ts_logger or ts_qt_utils.
        """
        manager = logs.initialize(to_file=bool(self.session.settings.get("log_to_file", False)))
        if manager is None:
            return None
        try:
            from ts_qt_utils.widgets.logger_widget import LoggerWidget, QtLogHandler
        except Exception as e:
            logger.warning("ts_qt_utils' LoggerWidget isn't available, so there's no log panel: %s", e)
            return None
        panel = LoggerWidget(self, title="Log")
        panel.setObjectName("logPanel")
        # LoggerWidget connects itself through ts_logger's registry of managers, which can lose
        # this app's manager (see logs._create_manager), so connect it to the manager directly.
        # Replacing the "qt" handler drops any handler the widget added itself.
        handler = QtLogHandler(name=logs.APP_NAME)
        manager.add_handler(handler, name="qt", replace=True)
        handler.log.connect(panel.log)
        index = self.ui.mainLayout.indexOf(self.ui.deadlinePanel)
        self.ui.mainLayout.insertWidget(index + 1, panel)
        log_file = logs.log_file()
        if log_file:
            logger.info("Log file: %s", log_file)
        return panel

    def row_settings(self, row):
        """A row as plain data for the session (see services/planner.py)."""
        table = self.ui.compTableWidget
        include = table.item(row, self.COL_INCLUDE)
        frame_mode = table.cellWidget(row, 3)
        frame_text = table.cellWidget(row, 2)
        preset = table.cellWidget(row, 4)
        settings = {
            "key": self.row_key(row),
            "item": self.row_locator(row),
            "include": include is not None and include.checkState() == QtCore.Qt.Checked,
            "preset": preset.currentText() if isinstance(preset, QtWidgets.QComboBox) else "",
            "frame_mode": self.MODES_BY_LABEL.get(frame_mode.currentText()) if isinstance(frame_mode, QtWidgets.QComboBox) else None,
            "frame_text": frame_text.text() if isinstance(frame_text, QtWidgets.QLineEdit) else "",
        }
        if self.session.can_publish:
            settings.update(self.row_publish_settings(row))
        return settings

    def active_rows(self):
        """The editable rows' settings, in table order."""
        return [self.row_settings(row) for row in range(self.ui.compTableWidget.rowCount())
                if not self.is_row_finished(row) and self.row_item(row) is not None]

    def add_table_row(self, item):
        """
            Add an editable row for a render queue item (snapshot) that can still be changed.
        """
        rowPosition, comp_name = self._new_row(item)

        # Add the status: an empty item (keeps selection/hover working) under a StatusTag
        statusItem = QtWidgets.QTableWidgetItem("")
        statusItem.setFlags(statusItem.flags() & ~QtCore.Qt.ItemIsEditable)
        self.ui.compTableWidget.setItem(rowPosition, 1, statusItem)
        self.ui.compTableWidget.setCellWidget(rowPosition, 1, StatusTag())

        item_status = item["status"]
        if item_status == base.QUEUED:
            self.set_row_status(rowPosition, "ready", "Template applied", "Template Applied | Ready to Render")
        elif item_status == base.UNQUEUED:
            self.set_row_status(rowPosition, "warning", "Not included",
                                "UNQUEUED - Not Included in Render Queue (tick Include to queue it again)")
        elif item_status == base.NEEDS_OUTPUT:
            self.set_row_status(rowPosition, "needs_output", "Apply a template", "Template Not Applied | Needs Output")
        else:
            self.set_row_status(rowPosition, "error", "Unknown status", "Unknown | Possible Error")

        # Frame range text
        frameRangeLineEdit = QtWidgets.QLineEdit()
        self.ui.compTableWidget.setCellWidget(rowPosition, 2, frameRangeLineEdit)

        # Frame range mode
        frameRangeComboBox = QtWidgets.QComboBox()
        frameRangeComboBox.setFocusPolicy(QtCore.Qt.StrongFocus)  # no focus from the mouse wheel
        frameRangeComboBox.insertItems(0, [self.WORK_AREA_TEXT, self.COMP_TEXT, self.SINGLE_FRAME_TEXT, self.CUSTOM_TEXT])
        frameRangeComboBox.setToolTip("Select the frame range to render")
        frameRangeComboBox.installEventFilter(self)
        self.ui.compTableWidget.setCellWidget(rowPosition, 3, frameRangeComboBox)

        # Render format (preset)
        renderFormatDropdown = QtWidgets.QComboBox()
        renderFormatDropdown.setFocusPolicy(QtCore.Qt.StrongFocus)  # no focus from the mouse wheel
        renderFormatDropdown.setToolTip("Select the render format template to use")
        renderFormatDropdown.installEventFilter(self)
        if self.presets:
            renderFormatDropdown.insertItems(0, list(self.presets.keys()))
        self.ui.compTableWidget.setCellWidget(rowPosition, 4, renderFormatDropdown)

        # Show the item's current template when it's one of the presets
        modules = item["outputModules"]
        current_template = modules[0]["name"] if modules else ""
        if current_template in self.presets:
            renderFormatDropdown.setCurrentIndex(renderFormatDropdown.findText(current_template))

        key = comp_name.data(self.ROW_KEY_ROLE)
        frameRangeComboBox.currentIndexChanged.connect(
            lambda *_: self.refresh_frame_range(frameRangeComboBox, frameRangeLineEdit, self._items_by_key.get(key)))

        # Propagation signals (currentTextChanged: same as currentIndexChanged[str], and exists in Qt6)
        frameRangeComboBox.currentTextChanged.connect(
            lambda text, w=frameRangeComboBox, c=3: self._on_combo_changed_propagate(w, text, c)
        )
        renderFormatDropdown.currentTextChanged.connect(
            lambda text, w=renderFormatDropdown, c=4: self._on_combo_changed_propagate(w, text, c)
        )
        frameRangeLineEdit.textEdited.connect(
            lambda text, w=frameRangeLineEdit, c=2: self._on_line_edit_edited(w, text, c)
        )

        self.refresh_frame_range(frameRangeComboBox, frameRangeLineEdit, item)

        # Include mirrors the item's render flag (unticked items are set to UNQUEUED on render)
        includeCheckBox = QtWidgets.QTableWidgetItem()
        includeCheckBox.setCheckState(QtCore.Qt.Unchecked if item_status == base.UNQUEUED else QtCore.Qt.Checked)
        includeCheckBox.setToolTip("Include this item in the render queue")
        self.ui.compTableWidget.setItem(rowPosition, self.COL_INCLUDE, includeCheckBox)

        if self.session.can_publish:
            self._add_publish_cells(rowPosition, item)

    ####################################################################################################
    # Finished rows and the Show finished filter
    ####################################################################################################
    FINISHED_TEXT_COLOUR = "#a09d98"

    def _next_row_key(self):
        self._row_key_counter += 1
        return self._row_key_counter

    def row_key(self, row):
        item = self.ui.compTableWidget.item(row, 0)
        return item.data(self.ROW_KEY_ROLE) if item is not None else None

    def row_for_key(self, key):
        """The current row of a row key, or -1."""
        table = self.ui.compTableWidget
        for row in range(table.rowCount()):
            if self.row_key(row) == key:
                return row
        return -1

    def is_row_finished(self, row):
        """True for a read-only row (a render queue item that rendered, stopped or failed)."""
        item = self.ui.compTableWidget.item(row, 0)
        return bool(item is not None and item.data(self.ROW_FINISHED_ROLE))

    def active_row_count(self):
        """Rows that can still be applied, rendered or submitted."""
        return sum(1 for row in range(self.ui.compTableWidget.rowCount()) if not self.is_row_finished(row))

    def finished_status_for(self, item_status):
        """(status key, title) for a render queue status that isn't editable."""
        return {
            base.DONE: ("done", "Done"),
            base.USER_STOPPED: ("stopped", "Stopped"),
            base.ERR_STOPPED: ("failed", "Failed"),
            base.WILL_CONTINUE: ("stopped", "Will continue"),
            base.RENDERING: ("busy", "Rendering"),
            base.UNQUEUED: ("submitted", "Farm"),
        }.get(item_status, ("error", "Unknown"))

    @staticmethod
    def output_paths(item):
        """The output file paths of a render queue item (snapshot), native paths."""
        if not item:
            return []
        return [m["path"] for m in item["outputModules"] if m["path"]]

    def add_finished_row(self, item, item_status):
        """
            Add a read-only row for a render queue item that isn't editable any more.
        """
        table = self.ui.compTableWidget
        row, _ = self._new_row(item)
        status_item = QtWidgets.QTableWidgetItem("")
        status_item.setFlags(status_item.flags() & ~QtCore.Qt.ItemIsEditable)
        table.setItem(row, 1, status_item)
        table.setCellWidget(row, 1, StatusTag())
        table.setItem(row, self.COL_INCLUDE, QtWidgets.QTableWidgetItem())

        outputs = self.output_paths(item)
        self._make_row_read_only(row, outputs)
        status, title = self.finished_status_for(item_status)
        self.set_row_status(row, status, "", self._finished_tooltip(title, outputs), title=title)
        self._show_finished_publish_info(row, item)

    def mark_row_finished(self, row, status, message, title=None, outputs=None):
        """
            Turn an editable row into a read-only finished row (after it rendered here).
            It stays visible until the table is rebuilt from a fresh queue.
        """
        outputs = outputs if outputs is not None else self.output_paths(self.row_item(row))
        self._make_row_read_only(row, outputs)
        self._set_row_session_finished(row)
        title = title or STATUS_TITLES.get(status, status)
        self.set_row_status(row, status, message, self._finished_tooltip(title, outputs, message), title=title)

    def _make_row_read_only(self, row, outputs):
        table = self.ui.compTableWidget
        was_blocked = table.blockSignals(True)  # no propagation from the check box changes below
        try:
            comp_item = table.item(row, 0)
            if not comp_item.data(self.ROW_FINISHED_ROLE):
                comp_item.setData(self.ROW_FINISHED_ROLE, self.ROW_FINISHED)
            comp_item.setForeground(QtGui.QBrush(QtGui.QColor(self.FINISHED_TEXT_COLOUR)))
            # Frame range, frame range type and template become one output path cell
            for col in (2, 3, 4):
                old_widget = table.cellWidget(row, col)
                table.removeCellWidget(row, col)  # deleted later, by the event loop
                if old_widget is not None:
                    old_widget.hide()  # gone now, even before that
            if table.columnSpan(row, 2) != 3:
                table.setSpan(row, 2, 1, 3)
            label = ElidedLabel(outputs[0] if outputs else "")
            label.setObjectName("finishedOutputLabel")
            label.setContentsMargins(6, 0, 6, 0)
            label.setToolTip("\n".join(outputs) if outputs else "No output")
            table.setCellWidget(row, 2, label)
            # No check boxes on a finished row
            item = table.item(row, self.COL_INCLUDE)
            if item is None:
                item = QtWidgets.QTableWidgetItem()
                table.setItem(row, self.COL_INCLUDE, item)
            item.setData(QtCore.Qt.CheckStateRole, None)
            item.setFlags(QtCore.Qt.ItemIsEnabled | QtCore.Qt.ItemIsSelectable)
            item.setToolTip("")
        finally:
            table.blockSignals(was_blocked)

    @staticmethod
    def _finished_tooltip(title, outputs, message=""):
        lines = [title + (": %s" % message if message else "")]
        lines.extend(outputs or [])
        return "\n".join(lines)

    def _set_row_session_finished(self, row):
        """Finished while the window is open: keep it visible with Show finished off."""
        item = self.ui.compTableWidget.item(row, 0)
        if item is not None:
            item.setData(self.ROW_FINISHED_ROLE, self.ROW_FINISHED_THIS_SESSION)
        queue_item = self.row_item(row)
        if queue_item is not None:
            self._session_finished.add(self._finished_key(queue_item))

    def apply_finished_filter(self, *args):
        """
            Hide finished rows unless Show finished is ticked (rows that finished in this
            session stay visible), and show how many there are on the toggle.
        """
        table = self.ui.compTableWidget
        show = self.ui.showFinishedCheckBox.isChecked()
        finished = 0
        for row in range(table.rowCount()):
            item = table.item(row, 0)
            state = item.data(self.ROW_FINISHED_ROLE) if item is not None else None
            if state in (self.ROW_FINISHED, self.ROW_FINISHED_THIS_SESSION):
                finished += 1
            table.setRowHidden(row, state == self.ROW_FINISHED and not show)
        self.ui.showFinishedCheckBox.setText("Show finished (%d)" % finished if finished else "Show finished")
        self.update_empty_state()
        self.refresh_summary()

    @staticmethod
    def _safe(func, default=None):
        try:
            return func()
        except Exception:
            return default

    ####################################################################################################
    # Context menu: per-row actions
    ####################################################################################################
    def update_context_menu(self):
        """Enable the actions that make sense for the right-clicked row."""
        row = getattr(self.ui, "contextMenuRow", -1)
        valid = row is not None and row >= 0
        finished = valid and self.is_row_finished(row)
        self.ui.matchSelectedCompsAction.setEnabled(valid and not finished)
        self.ui.jumpToCompAction.setEnabled(valid)
        self.ui.removeCompAction.setEnabled(valid)
        self.ui.openOutputFolderAction.setEnabled(valid)
        self.ui.requeueAction.setEnabled(finished)
        self.ui.copyJobIdAction.setVisible(bool(valid and self.row_job_id(row)))
        selected_finished = [r for r in self._get_selected_rows() if self.is_row_finished(r)]
        count = len(selected_finished) if row in selected_finished else 1
        self.ui.requeueAction.setText("Re-queue %d Items" % count if finished and count > 1 else "Re-queue")

    def open_output_folder(self):
        """Open the right-clicked row's output folder in Explorer / Finder."""
        row = self.get_row_from_cursor()
        if row < 0:
            return
        outputs = self.output_paths(self.row_item(row))
        folder = os.path.dirname(outputs[0]) if outputs else ""
        if not folder or not os.path.isdir(folder):
            self.warning_box("Open Output Folder", "The output folder doesn't exist yet:\n\n%s" % (folder or "No output set"))
            return
        QtGui.QDesktopServices.openUrl(QtCore.QUrl.fromLocalFile(folder))

    def requeue_finished_rows(self):
        """
            Re-queue the right-clicked finished row (and the other selected finished rows).
            After Effects can't render a finished item again, so a rendered item is duplicated
            (the copy comes back queued with the same settings); an item submitted to Deadline is
            queued again as it is.
        """
        row = self.get_row_from_cursor()
        if row < 0 or not self.is_row_finished(row):
            return
        rows = [r for r in self._get_selected_rows() if self.is_row_finished(r)]
        if row not in rows:
            rows = [row]
        for r in rows:
            job_id = self.row_job_id(r)
            if job_id:
                self._pending_tags.pop(job_id, None)
        locators = [loc for loc in (self.row_locator(r) for r in rows) if loc]
        try:
            results = self.session.requeue(locators)
        except base.HostError as e:
            self.alert_box("Re-queue", "After Effects could not re-queue the items:\n\n%s" % e)
            return
        failed = [r["message"] for r in results if r["status"] != base.OK]
        for message in failed:
            logger.error("Could not re-queue: %s", message)
        self.create_table_entries()
        count = len(locators) - len(set(r["id"].split(":")[1] for r in results if r["status"] != base.OK))
        self.show_hint("Re-queued %d item%s" % (count, "" if count == 1 else "s"))

    def show_hint(self, text, ms=10000):
        """Show a short message in the toolbar's hint area for a while."""
        self.ui.hintLabel.setText(text)
        self._hint_timer.stop()
        if ms:
            self._hint_timer.start(ms)

    ####################################################################################################
    # Local render: follow it live (render_monitor.LocalRenderMonitor)
    ####################################################################################################
    def start_render_monitor(self, already_rendering=False):
        """
            Start the local render (unless After Effects is already rendering) and update the
            table as each item renders.
        """
        table = self.ui.compTableWidget
        entries = []
        for row in range(table.rowCount()):
            item = self.row_item(row)
            if item is None:
                continue
            if self.is_row_finished(row) and not already_rendering:
                continue
            if item["status"] not in (base.QUEUED, base.RENDERING):
                continue
            comp = item["comp"]
            entries.append({"key": self.row_key(row), "item": base.locator(item),
                            "outputs": self.output_paths(item),
                            "expected": int(round(item["timeSpanDuration"] / comp["frameDuration"]))})

        follower = RenderFollower(entries, count_frames=not already_rendering)
        monitor = render_monitor.LocalRenderMonitor(self.session.host, follower, parent=self)
        monitor.item_changed.connect(self._on_render_item_changed)
        monitor.finished.connect(self._on_render_finished)
        self._render_monitor = monitor
        # Locked while rendering (rows are updated by key; scrolling still works)
        self.toggle_buttons(False)

        if not already_rendering:
            monitor.take_baselines()  # list existing frames before any are written
            try:
                self.session.start_render(show_window=True)
            except base.HostError as e:
                logger.error(traceback.format_exc())
                monitor.stop()
                self._render_monitor = None
                self.toggle_buttons(True)
                self.alert_box("Render", "After Effects could not start the render:\n\n%s" % e)
                return
        monitor.start()
        self.show_hint("Rendering in After Effects…", ms=None)

    def _on_render_item_changed(self, key, state, message):
        row = self.row_for_key(key)
        if row < 0:
            return
        if state == render_monitor.WAITING:
            self.set_row_status(row, "waiting", message, "Waiting for the render to reach this comp")
        elif state == render_monitor.RENDERING:
            self.set_row_status(row, "busy", message, "Rendering in After Effects", title="Rendering")
        elif state == render_monitor.NOT_RENDERED:
            if not self.is_row_finished(row):
                self.set_row_status(row, "ready", "Not rendered", "Still queued: the render ended before this comp")
        else:
            status = {render_monitor.DONE: "done", render_monitor.STOPPED: "stopped",
                      render_monitor.FAILED: "failed"}[state]
            outputs = None
            monitor = self._render_monitor
            if monitor is not None:
                outputs = monitor.outputs(key)
            if self.is_row_finished(row):
                title = STATUS_TITLES.get(status, status)
                self.set_row_status(row, status, message, self._finished_tooltip(title, outputs or [], message),
                                    title=title)
                self._set_row_session_finished(row)
            else:
                self.mark_row_finished(row, status, message, outputs=outputs)
            if state == render_monitor.DONE and key in self._local_publishes:
                self._rendered_publishes.append(key)
            self.apply_finished_filter()

    def submit_local_publish(self, row, publish):
        """
            Send a rendered item's cookbook-publish job to the farm (publishing is always
            offloaded to Deadline). A failure is shown on the row; the render is kept.
            Returns True if it was sent.
        """
        result = {}

        def _submit():
            result["job_id"] = self.session.submit_publish(publish, log=self.thread_log)

        try:
            self.run_blocking_in_thread(_submit)
        except Exception as e:
            if row >= 0:
                self.set_row_status(row, "warning", "Publish not sent",
                                    "Rendered, but the publish job couldn't be sent to Deadline:\n%s" % e)
            return False
        logger.info("Sent the publish of %s to Deadline: job %s", publish["data"]["outputs"], result.get("job_id"))
        return True

    def _on_render_finished(self, summary):
        # Kept until the window closes: its frame counting thread stops a moment after the render
        self._finished_render_monitor = self._render_monitor
        self._render_monitor = None
        self.toggle_buttons(True)
        counts = summary.get("counts", {})
        parts = []
        for state, label in ((render_monitor.DONE, "done"), (render_monitor.FAILED, "failed"),
                             (render_monitor.STOPPED, "stopped"), (render_monitor.NOT_RENDERED, "not rendered")):
            if counts.get(state):
                parts.append("%d %s" % (counts[state], label))
        text = "Render finished in %s: %s" % (render_monitor.format_seconds(summary.get("seconds", 0)),
                                              ", ".join(parts) or "nothing rendered")
        if summary.get("error"):
            text = "Stopped following the render: %s" % summary["error"]
        logger.info(text)
        self.show_hint(text, ms=30000)
        try:
            self.session.refresh()
        except base.HostError:
            pass
        self.submit_rendered_publishes()

    def submit_rendered_publishes(self):
        """After a local render, send the cookbook-publish job of each item that rendered."""
        keys, self._rendered_publishes = self._rendered_publishes, []
        publishes = [(key, self._local_publishes.pop(key)) for key in keys if key in self._local_publishes]
        self._local_publishes.clear()  # items that didn't render aren't published
        if not publishes:
            return
        self.toggle_buttons(False)
        sent = 0
        for key, publish in publishes:
            row = self.row_for_key(key)
            if self.submit_local_publish(row, publish):
                sent += 1
        self.toggle_buttons(True)
        self.show_hint("Sent %d publish job(s) to Deadline" % sent, ms=30000)

    ####################################################################################################
    # Deadline jobs: farm rows (deadline_monitor)
    #
    # After a submission each item is unqueued and its comment gets "[Deadline <job id> <state>]".
    # The table shows those items as read-only farm rows and follows their jobs while the window
    # is open; when it's reopened the rows come back from the comments and catch up in one request.
    ####################################################################################################
    # Deadline state -> (status key, title)
    FARM_STATUS = {
        deadline_monitor.QUEUED: ("submitted", "Queued"),
        deadline_monitor.RENDERING: ("busy", "On farm"),
        deadline_monitor.SUSPENDED: ("stopped", "Suspended"),
        deadline_monitor.COMPLETED: ("done", "Done"),
        deadline_monitor.FAILED: ("failed", "Failed"),
        deadline_monitor.NOT_FOUND: ("error", "Not found"),
        deadline_monitor.UNKNOWN: ("submitted", "Farm"),
    }

    def row_job_id(self, row):
        item = self.ui.compTableWidget.item(row, 0)
        job_id = item.data(self.ROW_JOB_ROLE) if item is not None else None
        return job_id or None

    def rows_for_job(self, job_id):
        table = self.ui.compTableWidget
        return [row for row in range(table.rowCount()) if self.row_job_id(row) == job_id]

    def add_farm_row(self, item, job_id, state):
        """A read-only row for an item submitted to Deadline (state: last known, from the comment)."""
        self.add_finished_row(item, base.UNQUEUED)
        row = self.ui.compTableWidget.rowCount() - 1
        info = self._farm_jobs.get(job_id) or {"state": state, "done": 0, "total": 0, "failed_tasks": 0,
                                               "stale": state != deadline_monitor.COMPLETED}
        self._set_farm_row(row, job_id, info["state"])
        self.show_farm_status(row, job_id, info)

    def _set_farm_row(self, row, job_id, state=None):
        """Mark a farm row: followed while its job runs, finished (hideable) once it completed."""
        comp_item = self.ui.compTableWidget.item(row, 0)
        comp_item.setData(self.ROW_JOB_ROLE, job_id)
        state = state or self._farm_jobs.get(job_id, {}).get("state")
        done = state == deadline_monitor.COMPLETED
        if not done:
            comp_item.setData(self.ROW_FINISHED_ROLE, self.ROW_FARM)
        elif job_id in self._farm_done_this_session:
            comp_item.setData(self.ROW_FINISHED_ROLE, self.ROW_FINISHED_THIS_SESSION)
        else:
            comp_item.setData(self.ROW_FINISHED_ROLE, self.ROW_FINISHED)

    def show_farm_status(self, row, job_id, info):
        """Show a Deadline job's state in a farm row."""
        state = info.get("state", deadline_monitor.UNKNOWN)
        status, title = self.FARM_STATUS.get(state, self.FARM_STATUS[deadline_monitor.UNKNOWN])
        done, total = info.get("done", 0), info.get("total", 0)
        tasks = "%d/%d tasks" % (done, total) if total else ""
        if info.get("stale"):
            message = "Job %s  ·  checking…" % job_id[-8:]
        elif state == deadline_monitor.QUEUED:
            message = "Job %s" % job_id[-8:]
        elif state == deadline_monitor.COMPLETED:
            message = "Deadline  ·  %d tasks" % total if total else "Deadline"
        elif state == deadline_monitor.FAILED:
            message = "%d task%s failed" % (info.get("failed_tasks", 0), "" if info.get("failed_tasks") == 1 else "s") \
                if info.get("failed_tasks") else tasks
        elif state == deadline_monitor.NOT_FOUND:
            message = "Job %s deleted?" % job_id[-8:]
        else:
            message = tasks
            if info.get("failed_tasks"):
                message += "  ·  %d failed" % info["failed_tasks"]
        label = self.ui.compTableWidget.cellWidget(row, 2)
        output = label.toolTip() if label is not None else ""
        tooltip = "Deadline job %s%s\n%s%s" % (
            job_id, (" (%s)" % info["name"]) if info.get("name") else "",
            "Last known state, checking Deadline…" if info.get("stale") else "%s  %s" % (title, message),
            ("\n" + output) if output else "")
        self.set_row_status(row, status, message, tooltip, title=title)

    def on_job_submitted(self, key, job_id):
        """A row's job was accepted by Deadline (linked once the submission ends)."""
        self._submitted_jobs.append((key, job_id))

    def link_submitted_jobs(self):
        """
            After a submission: tag each submitted item's comment with its job, unqueue it (so
            Render Locally / Submit don't send it again) and turn its row into a farm row.
            No extra save: the change is stored at the next save (After Effects asks before
            closing a modified project).
        """
        submitted, self._submitted_jobs = self._submitted_jobs, []
        links = []
        for key, job_id in submitted:
            row = self.row_for_key(key)
            locator = self.row_locator(row) if row >= 0 else None
            if locator is not None:
                links.append((row, locator, job_id))
        if not links:
            return
        try:
            results = self.session.link_jobs([(locator, job_id) for _, locator, job_id in links])
        except base.HostError as e:
            logger.error("Could not link the Deadline jobs: %s", e)
            return
        failed = set(r["id"].split(":")[1] for r in results if r["status"] != base.OK)
        for i, (row, locator, job_id) in enumerate(links):
            if str(i) in failed:
                logger.error("Could not link %s to Deadline job %s", self.ui.compTableWidget.item(row, 0).text(), job_id)
                continue
            self._make_row_read_only(row, self.output_paths(self.row_item(row)))
            self._set_farm_row(row, job_id)
            self._farm_jobs.setdefault(job_id, {"state": deadline_monitor.QUEUED, "done": 0, "total": 0,
                                                "failed_tasks": 0})
            self.show_farm_status(row, job_id, self._farm_jobs[job_id])
        self.apply_finished_filter()
        self.sync_deadline_monitor()

    def deadline_job_monitor(self):
        if self._deadline_monitor is None:
            self._deadline_monitor = deadline_monitor.DeadlineJobMonitor(
                self.session.deadline_connection(), parent=self)
            self._deadline_monitor.job_updated.connect(self.on_deadline_job_updated)
            self._deadline_monitor.error.connect(self.on_deadline_monitor_error)
        return self._deadline_monitor

    def sync_deadline_monitor(self):
        """Follow the jobs of the farm rows that aren't complete."""
        job_ids = set()
        for row in range(self.ui.compTableWidget.rowCount()):
            job_id = self.row_job_id(row)
            if job_id and self.ui.compTableWidget.item(row, 0).data(self.ROW_FINISHED_ROLE) == self.ROW_FARM:
                job_ids.add(job_id)
        if job_ids or self._deadline_monitor is not None:
            self.deadline_job_monitor().set_jobs(job_ids)

    def on_deadline_job_updated(self, job_id, info):
        previous = self._farm_jobs.get(job_id, {}).get("state")
        self._farm_jobs[job_id] = info
        self._last_deadline_error = None
        completed = info["state"] == deadline_monitor.COMPLETED
        if completed and previous != deadline_monitor.COMPLETED:
            self._farm_done_this_session.add(job_id)
        for row in self.rows_for_job(job_id):
            self._set_farm_row(row, job_id)
            self.show_farm_status(row, job_id, info)
        if completed:
            self.apply_finished_filter()
        # Keep the comment's state current (written when the state changes, not for progress)
        self._pending_tags[job_id] = info["state"]
        if not self._tag_timer.isActive():
            self._tag_timer.start(500)

    def on_deadline_monitor_error(self, error):
        if error != self._last_deadline_error:
            self._last_deadline_error = error
            self.show_hint("Can't reach Deadline (%s); showing the last known state" % error, ms=20000)

    def flush_job_tags(self, force=False):
        """
            Write changed job states into the item comments. Waits while other After Effects
            work runs (the table is locked then), so it never interleaves with it.
        """
        if not self._pending_tags:
            return
        if not force and self.ui.compTableWidget.is_locked():
            self._tag_timer.start(1000)
            return
        pending, self._pending_tags = self._pending_tags, {}
        try:
            self.session.update_job_tags(pending)
        except base.HostError as e:
            logger.debug("Could not update the Deadline tags: %s" % e)

    def copy_job_id(self):
        row = self.get_row_from_cursor()
        job_id = self.row_job_id(row) if row >= 0 else None
        if job_id:
            QtWidgets.QApplication.clipboard().setText(job_id)
            self.show_hint("Copied job ID %s" % job_id)

    def populate_presets(self, widget=None):
        """
            The render formats (output module presets) from the settings.

            :param widget: a combo box to fill with the preset names, if given.
        """
        self.presets = dict(self.session.settings.render_presets())
        if widget:
            widget.insertItems(-1, list(self.presets.keys()))

    def connect_signals_and_slots(self):
        """
            Connect the signals and slots
        """
        # Connect the buttons
        self.ui.submitButton.clicked.connect(self.apply_and_submit)
        self.ui.renderButton.clicked.connect(self.render_current_queue_items)
        self.ui.addButton.clicked.connect(self.create_render_queue_items)
        self.ui.applyButton.clicked.connect(self.apply_to_render_queue_items)
        self.ui.refreshButton.clicked.connect(self.create_table_entries)
        self.ui.clearButton.clicked.connect(self.clear_render_queue_items)
        self.ui.cancelButton.clicked.connect(self.close)
        self.ui.deadlinePanel.toggle_button.clicked.connect(lambda: self.populate_deadline_settings(wait=False))

        # Keep the collapsed Deadline summary current
        for combo in (self.ui.deadline_pool, self.ui.deadline_group):
            combo.currentTextChanged.connect(self.update_deadline_summary)
        for line_edit in (self.ui.deadline_priority, self.ui.deadline_frames_per_task):
            line_edit.textChanged.connect(self.update_deadline_summary)
        self.ui.deadline_submit_as_suspended.toggled.connect(self.update_deadline_summary)

        # Connect the deadline settings
        #Machine List
        self.ui.deadline_machine_list.button.clicked.connect(self.show_machine_list_dialog)
        self.ui.deadline_machine_list.button.setToolTip("Select the machines to submit to")

        # Limit Groups
        self.ui.deadline_limits.button.clicked.connect(self.show_limit_group_list_dialog)
        self.ui.deadline_limits.button.setToolTip("Select the limit groups to submit to")

        # Connect custom actions, pass the table cell widget user data from column 0
        self.ui.removeCompAction.triggered.connect(self.remove_comp)
        self.ui.jumpToCompAction.triggered.connect(self.jump_to_comp)
        self.ui.removeSelectedCompsAction.triggered.connect(self.remove_selected_comps)
        self.ui.matchSelectedCompsAction.triggered.connect(self.match_selected_to_current_row)
        self.ui.refreshAction.triggered.connect(self.create_table_entries)
        self.ui.openOutputFolderAction.triggered.connect(self.open_output_folder)
        self.ui.requeueAction.triggered.connect(self.requeue_finished_rows)
        self.ui.copyJobIdAction.triggered.connect(self.copy_job_id)
        self.ui.contextMenu.aboutToShow.connect(self.update_context_menu)
        self.ui.showFinishedCheckBox.toggled.connect(self.apply_finished_filter)

        # Propagation signals
        self.ui.compTableWidget.itemChanged.connect(self._on_table_item_changed)

    def refresh_frame_range(self, frameRangeComboBox, frameRangeLineEdit, item):
        """
            Show the frame range for the row's mode; the text can only be edited for a custom
            range or a single frame.
        """
        mode = self.MODES_BY_LABEL.get(frameRangeComboBox.currentText())
        if mode is None or item is None:
            return
        frameRangeLineEdit.clear()
        frameRangeLineEdit.setValidator(QtGui.QIntValidator() if mode == frame_ranges.SINGLE else None)
        frameRangeLineEdit.setEnabled(mode in frame_ranges.EDITABLE)
        frameRangeLineEdit.setText(frame_ranges.default_text(mode, item["comp"], self.first_frame, self.last_frame))

    def create_render_queue_items(self):
        """
            Add the comps selected in the Project panel to the render queue (comps that already
            have an item that can still be changed are skipped), then list the queue.
        """
        self.toggle_buttons(False)
        try:
            added = self.session.add_selected_comps()
            if added:
                self.show_hint("Added %d comp%s" % (added, "" if added == 1 else "s"))
        except base.HostError as e:
            logger.error("Could not add the selected comps: %s", e)
            self.show_hint("Could not add the selected comps: %s" % e, ms=20000)
        finally:
            self.create_table_entries()
            self.toggle_buttons()

    def apply_to_render_queue_items(self):
        """
            Apply the included rows' templates, frame ranges and output paths, as one undo step
            in After Effects. Rows that can't be applied show why and are left out (Include off).

            Returns:
                bool: False if nothing could be applied (no rows, or After Effects unreachable).
        """
        self.toggle_buttons(False)
        start_time = time.time()
        try:
            rows = self.active_rows()
            if not rows:
                self.alert_box("No render queue items", "Please add some render queue items to apply the changes to")
                return False
            included = [r for r in rows if r["include"]]
            for settings in included:
                self.set_row_status(self.row_for_key(settings["key"]), "busy", "Applying", title="Applying")
            self.show_progress_bar(format_text="Applying to %d render queue item%s..."
                                   % (len(included), "" if len(included) == 1 else "s"))
            self.ui.progressBar.setMaximum(0)  # busy: it's one batch in After Effects
            QtWidgets.QApplication.processEvents()
            try:
                results = self.session.apply(rows)
            except base.HostError as e:
                logger.error(traceback.format_exc())
                for settings in included:
                    self.set_row_status(self.row_for_key(settings["key"]), "error", "Apply failed", str(e))
                self.alert_box("Apply", "After Effects could not apply the settings:\n\n%s" % e)
                return False
            applied = 0
            for result in results:
                row = self.row_for_key(result.key)
                if row < 0:
                    continue
                self._items_by_key[result.key] = self.session.item(self._items_by_key[result.key] and base.locator(self._items_by_key[result.key])) or self._items_by_key[result.key]
                if result.ok:
                    applied += 1
                    self.set_row_status(row, "ready", "Template applied",
                                        "Template Applied | Ready to Render\n%s" % (result.output or ""))
                else:
                    self.set_row_status(row, "error", result.message.split("\n")[0][:60],
                                        "Template Not Applied | %s" % result.message)
                    include = self.ui.compTableWidget.item(row, self.COL_INCLUDE)
                    if include is not None:
                        include.setCheckState(QtCore.Qt.Unchecked)
            published = self.sync_publish_rows(rows)
            for key, result in (published or {}).items():
                row = self.row_for_key(key)
                if row < 0:
                    continue
                if result.get("error"):
                    if self.row_status(row) != "error":
                        self.set_row_status(row, "warning", "Publish: %s" % result["error"][:50],
                                            "Not set up for publishing: %s" % result["error"])
                elif self.row_publish_settings(row)["publish"] and self.row_status(row) == "ready":
                    self.set_row_status(row, "ready", result["productName"] or "Template applied",
                                        "Template Applied | Ready to Render\nPublishes as %s to %s / %s"
                                        % (result["productName"], self._row_contexts[key]["folder_path"],
                                           self._row_contexts[key]["task"]))
            logger.debug("Applied %d of %d rows in %.1fs", applied, len(included), time.time() - start_time)
            return applied > 0
        finally:
            self.hide_progress_bar()
            self.toggle_buttons()

    ####################################################################################################
    # Worker threads
    #
    # Widgets and the After Effects host are only used on the GUI thread. The session's run_*
    # methods only write files and run AfterFX.com / Deadline, so they can run in a worker thread.
    ####################################################################################################
    def run_blocking_in_thread(self, func):
        """
            Run func() in a worker thread while keeping the UI responsive, and wait for it.
            func must not touch widgets or the host. Its exception, if any, is re-raised here.

            Closing the window is refused while this runs (see closeEvent), so the thread
            can't outlive the widgets.
        """
        outcome = {"error": None, "traceback": ""}

        def _call():
            try:
                func()
            except Exception as exc:
                # No logging here: this runs in the worker thread.
                outcome["error"] = exc
                outcome["traceback"] = traceback.format_exc()

        thread = QtCore.QThread(self)
        worker = _CallableWorker(_call)
        worker.moveToThread(thread)
        loop = QtCore.QEventLoop(self)

        thread.started.connect(worker.run)
        worker.finished.connect(thread.quit)
        worker.finished.connect(worker.deleteLater)
        thread.finished.connect(loop.quit)

        self._busy_count += 1
        try:
            thread.start()
            loop.exec_()
        finally:
            thread.wait()
            thread.deleteLater()
            self._busy_count -= 1

        if outcome["error"] is not None:
            logger.error(outcome["traceback"])
            raise outcome["error"]

    def process_queue_items_for_render(self):
        """
            Prepare a local render: save the project, then for each included row write the
            manifests and a copy of the project (the render scene) next to its output. Rows left
            out are unqueued.

            Returns:
                bool: True if the render can start.
        """
        self.toggle_buttons(False)

        if not self.run_project_checks():
            return False

        if self.active_row_count() == 0:
            self.warning_box("No render queue items available",
                             "Please add some render queue items or refresh the table to Render the current items")
            return False

        if not self.question_box("Save Project",
                                 "Saving is required before rendering. Do you want to save the current project?"):
            return False
        try:
            self.session.save()
            logger.info("Project saved")
            jobs, errors = self.session.prepare_local_render(self.active_rows())
        except (base.HostError, SessionError) as e:
            self.alert_box("Render", str(e))
            return False

        for key, message in errors.items():
            row = self.row_for_key(key)
            self.set_row_status(row, "error", "Render scene failed", message)
            include = self.ui.compTableWidget.item(row, self.COL_INCLUDE)
            if include is not None:
                include.setCheckState(QtCore.Qt.Unchecked)

        self.show_progress_bar(format_text="Processing render queue items...")
        for index, job in enumerate(jobs):
            row = self.row_for_key(job["key"])
            self.update_progress_bar_format("Render scene and manifest for %s..." % job["comp_name"])
            self.update_progress_bar(int(index / max(1, len(jobs)) * 100))
            try:
                # Files and AfterFX.com only: off the GUI thread so the UI stays live
                self.run_blocking_in_thread(lambda job=job: self.session.run_local_job(job, log=self.thread_log))
            except Exception as e:
                self.set_row_status(row, "error", "Render scene failed", str(e))
                include = self.ui.compTableWidget.item(row, self.COL_INCLUDE)
                if include is not None:
                    include.setCheckState(QtCore.Qt.Unchecked)
                try:
                    self.session.set_included([job["item"]], False)
                except base.HostError:
                    pass
                continue
            self.set_row_status(row, "rendering", "Render scene saved",
                                "Local Render | Ready to Render - Render Scene Created\n%s" % job["render_scene_path"])
            if job.get("publish"):
                self._local_publishes[job["key"]] = job["publish"]

        self.update_progress_bar(100)
        self.hide_progress_bar()
        # Rows left out are unqueued now: show it
        for row in range(self.ui.compTableWidget.rowCount()):
            if self.is_row_finished(row):
                continue
            item = self.session.item(self.row_locator(row)) if self.row_locator(row) else None
            if item is not None:
                self._items_by_key[self.row_key(row)] = item
                if item["status"] == base.UNQUEUED:
                    self.set_row_status(row, "warning", "Not included", "UNQUEUED - Not Included in Render Queue")
        self.toggle_buttons()
        return bool(jobs)

    def clear_render_queue_items(self):
        """
            Remove rendered and stopped items, and items whose Deadline job completed, from the
            After Effects render queue (failed farm jobs stay).
        """
        job_states = dict((job_id, info.get("state")) for job_id, info in self._farm_jobs.items())
        try:
            count = self.session.clear_finished(job_states)
        except base.HostError as e:
            self.alert_box("Clear Finished", "After Effects could not clear the items:\n\n%s" % e)
            return
        self._session_finished.clear()
        self.create_table_entries()
        self.message_box("Clear Render Queue Items", "Cleared %s completed render queue items from the render queue." % count)

    def render_current_queue_items(self):
        """
            Apply, prepare the render scenes, then render the queue locally and follow it.
        """
        if self.active_row_count() == 0:
            self.warning_box("Render", "There is nothing in the table to render.")
            return

        try:
            # Same as Submit: apply templates, frame ranges and output paths first
            self.apply_to_render_queue_items()
            ready_to_render = self.process_queue_items_for_render()
        except Exception as e:
            logger.error(traceback.format_exc())
            self.hide_progress_bar()
            self.alert_box("Render", "Failed to prepare the render:\n\n%s" % e)
            ready_to_render = False

        if not ready_to_render:
            self.toggle_buttons()
            return

        logger.debug("Starting render of current render queue items")
        self.start_render_monitor()

    def run_project_checks(self):
        """
            A saved project with something in the render queue. Shows a warning otherwise.

            Returns: True if the checks pass.
        """
        try:
            self.session.check_project()
        except SessionError as e:
            self.warning_box("Render queue", str(e))
            return False
        except base.HostError as e:
            self.alert_box("Render queue", "Can't read the After Effects project:\n\n%s" % e)
            return False
        return True

    ####################################################################################################
    # Look: ts_qt_utils theme, status cells, summary tags, empty state, saved UI state
    ####################################################################################################
    UI_SETTINGS = ("Territory", "AERenderQueueUI2")  # 2: the publish columns (an old layout can't be restored)

    # Summary tags in the header, left to right. Core tags are always shown (greyed at zero) so
    # nothing moves as counts change; the occasional ones sit on the left and only appear when
    # they have rows, so they never push the core tags around.
    SUMMARY_OCCASIONAL = (
        ("done", "Done"),
        ("stopped", "Stopped"),
        ("rendering", "Render ready"),
        ("warning", "Skipped"),
    )
    # Statuses counted under another summary tag
    SUMMARY_ALIASES = {"failed": "error", "waiting": "busy"}
    SUMMARY_CORE = (
        ("ready", "Ready"),
        ("needs_output", "Needs output"),
        ("busy", "In progress"),
        ("submitted", "Submitted"),
        ("error", "Error"),
    )
    SUMMARY_ORDER = SUMMARY_OCCASIONAL + SUMMARY_CORE
    # Status changes can come in bursts (several per comp while applying); update at most this often
    SUMMARY_REFRESH_MS = 80

    def apply_theme(self):
        """
            Apply the ts_qt_utils dark theme (plus app overrides) to this window. Without
            ts_qt_utils the default Qt look is kept.
        """
        self._qss = build_stylesheet()
        if self._qss:
            # A QWidget subclass only paints a stylesheet background with WA_StyledBackground
            self.setObjectName("renderQueueDialog")
            self.setAttribute(QtCore.Qt.WA_StyledBackground, True)
            self.setStyleSheet(self._qss)

    def style_popup(self, widget):
        """
            Give a dialog the same stylesheet (a top-level dialog doesn't inherit this widget's).
        """
        if self._qss:
            widget.setStyleSheet(self._qss)

    def get_scene_description(self):
        """
            "<project file>  ·  <project>  ·  After Effects <version>" for the header.
        """
        parts = [self.get_scene_name() or "Unsaved project", self.project_name,
                 "After Effects %s" % str(self.ae_version).split("x")[0]]
        return "  ·  ".join(part for part in parts if part)

    def set_row_status(self, row, status, message="", tooltip="", title=None):
        """
            Show a status in a row's Status cell.

            Arguments:
                row (int): Table row.
                status (str): A key of ui.theme.STATUSES ("ready", "needs_output", "error",
                    "warning", "busy", "submitted", "rendering").
                message (str): Short text next to the status.
                tooltip (str): Full detail on hover.
                title (str): Overrides the status' default title (e.g. "Applying").
        """
        table = self.ui.compTableWidget
        if row < 0 or row >= table.rowCount():
            return
        tag = table.cellWidget(row, 1)
        if not isinstance(tag, StatusTag):
            tag = StatusTag()
            table.setCellWidget(row, 1, tag)
        tag.set_status(status, message, tooltip, title=title)
        self.refresh_summary()

    def row_status(self, row):
        """
            The status key shown in a row, or None.
        """
        tag = self.ui.compTableWidget.cellWidget(row, 1)
        return tag.status if isinstance(tag, StatusTag) else None

    def build_summary_tags(self):
        """
            Create the header summary tags once, in fixed slots with fixed widths.
        """
        self._summary_timer = QtCore.QTimer(self)
        self._summary_timer.setSingleShot(True)
        self._summary_timer.setInterval(self.SUMMARY_REFRESH_MS)
        self._summary_timer.timeout.connect(self.update_summary_now)

        core_keys = [key for key, _ in self.SUMMARY_CORE]
        for key, label in self.SUMMARY_ORDER:
            tag = StatusTag(framed=True)
            self.ui.summaryLayout.addWidget(tag)
            # Size for a two-digit count, then lock the width of the visible frame (the InfoTag,
            # or the whole tag in the fallback) so changing numbers don't resize it and the
            # gaps between tags stay even
            tag.set_status(key, label, title="99")
            frame = tag.frame_widget()
            frame.ensurePolished()
            frame.adjustSize()
            frame.setFixedWidth(frame.sizeHint().width() + 2)
            # ...and the slot around it, so a narrow window can't squeeze (clip) the frame
            tag.setFixedWidth(tag.sizeHint().width())
            tag.setVisible(key in core_keys)
            self._summary_tags[key] = tag

    def refresh_summary(self):
        """
            Ask for a header summary update. Bursts of status changes are combined into one
            update at most every SUMMARY_REFRESH_MS.
        """
        timer = getattr(self, "_summary_timer", None)
        if timer is None:
            return
        if not timer.isActive():
            timer.start()

    def update_summary_now(self):
        """
            Update the header tags with the number of rows in each status.
        """
        counts = {}
        table = self.ui.compTableWidget
        for row in range(table.rowCount()):
            if table.isRowHidden(row):
                continue
            status = self.row_status(row)
            status = self.SUMMARY_ALIASES.get(status, status)
            counts[status] = counts.get(status, 0) + 1

        core_keys = [key for key, _ in self.SUMMARY_CORE]
        for key, label in self.SUMMARY_ORDER:
            tag = self._summary_tags.get(key)
            if tag is None:
                continue
            count = counts.get(key, 0)
            if key not in core_keys:
                tag.setVisible(count > 0)
            if count:
                tag.set_status(key, label, tooltip="%d comp(s): %s" % (count, label.lower()), title=str(count))
            else:
                tag.set_status("idle", label, tooltip="No comps: %s" % label.lower(), title="0")

    def update_empty_state(self, text=None):
        """
            Show the empty-state message over the table when it has no rows.
        """
        label = self.ui.emptyStateLabel
        table = self.ui.compTableWidget
        hidden = sum(1 for row in range(table.rowCount()) if table.isRowHidden(row))
        if not text:
            if table.rowCount() == 0:
                text = "The render queue is empty.\n\nSelect comps in the Project panel, then click Add Selected Comps."
            else:
                text = ("Nothing queued to render.\n\n%d finished item%s hidden: tick Show finished to see them, "
                        "or select comps in the Project panel and click Add Selected Comps."
                        % (hidden, " is" if hidden == 1 else "s are"))
        label.setText(text)
        empty = table.rowCount() == hidden
        if empty:
            label.resize(self.ui.compTableWidget.viewport().size())
        label.setVisible(empty)
        self.refresh_summary()

    def update_deadline_summary(self, *args):
        """
            The one-line Deadline summary next to the collapsed panel's toggle.
        """
        if not hasattr(self, "_deadline_summary"):
            return
        if self.deadline_settings_initialized:
            pool = self.ui.deadline_pool.currentText()
            group = self.ui.deadline_group.currentText()
            priority = self.ui.deadline_priority.text() or self.deadline_defaults.get("priority", "")
            chunk = self.ui.deadline_frames_per_task.text() or self.deadline_defaults.get("frames_per_task", "")
            suspended = self.ui.deadline_submit_as_suspended.isChecked()
            loading = ""
        else:
            pool = self.ae_default_pool or "none"
            group = self.deadline_defaults.get("group", "")
            priority = self.deadline_defaults.get("priority", "")
            chunk = self.deadline_defaults.get("frames_per_task", "")
            suspended = False
            loading = "  ·  loading pools…"

        message = "Pool %s  ·  Group %s  ·  Priority %s  ·  %s frames/task%s%s" % (
            pool or "none", group or "none", priority, chunk,
            "  ·  Suspended" if suspended else "", loading)
        self._deadline_summary.set_status(
            "submitted", message, tooltip="Deadline settings used for Submit to Deadline", title="Farm")

    def save_ui_state(self):
        """
            Remember window geometry and column widths between sessions.
        """
        try:
            settings = QtCore.QSettings(*self.UI_SETTINGS)
            settings.setValue(self.HEADER_STATE_KEY, self.ui.compTableWidget.horizontalHeader().saveState())
            settings.setValue("window_geometry", self.window().saveGeometry())
            settings.setValue("show_finished", self.ui.showFinishedCheckBox.isChecked())
        except Exception as e:
            logger.debug("Could not save UI state: %s" % e)

    def restore_ui_state(self):
        """
            Restore column widths now, and the window geometry once the window exists.
        """
        try:
            settings = QtCore.QSettings(*self.UI_SETTINGS)
            show_finished = settings.value("show_finished", False)
            self.ui.showFinishedCheckBox.setChecked(show_finished in (True, "true", "1", 1))
            header_state = settings.value(self.HEADER_STATE_KEY)
            if header_state:
                self.ui.compTableWidget.horizontalHeader().restoreState(header_state)
            geometry = settings.value("window_geometry")
            if geometry:
                # The launcher may wrap this widget in a window after __init__, so wait for it
                QtCore.QTimer.singleShot(0, lambda: self.window().restoreGeometry(geometry))
        except Exception as e:
            logger.debug("Could not restore UI state: %s" % e)

    ####################################################################################################
    # Dialog parenting
    #
    # Every dialog/message box this window creates is parented to the window. Never to None: an
    # ownerless top-level window is what lets Qt / the Python process lose track of who owns a
    # dialog. Widgets are also only ever created on the GUI thread.
    ####################################################################################################
    def dialog_parent(self):
        """
            The widget to parent dialogs to: the window this widget is in. Never None: an ownerless
            top-level window can lose track of who owns a dialog.
        """
        window = self.window()
        return window if window is not None else self

    @staticmethod
    def _on_gui_thread():
        app = QtCore.QCoreApplication.instance()
        return app is not None and QtCore.QThread.currentThread() == app.thread()

    def _exec_message_box(self, icon, title, text, buttons=QtWidgets.QMessageBox.Ok, default_button=QtWidgets.QMessageBox.Ok):
        """
            Show a parented, modal message box and return the clicked button.
            Off the GUI thread it only logs (creating widgets there crashes Qt).
        """
        if not self._on_gui_thread():
            logger.error("Message box requested off the GUI thread, not shown: %s - %s" % (title, text))
            return QtWidgets.QMessageBox.NoButton

        box = QtWidgets.QMessageBox(icon, title, str(text), buttons, self.dialog_parent())
        self.style_popup(box)
        box.setDefaultButton(default_button)
        box.setWindowModality(QtCore.Qt.WindowModal)
        try:
            return box.exec_()
        finally:
            box.deleteLater()

    def alert_box(self, title, text):
        """
            Display an alert box

            Arguments:
                title: The title of the alert box
                text: The text of the alert box

            Returns: None
        """
        logger.debug("Displaying Alert Box: %s" % text)
        self._exec_message_box(QtWidgets.QMessageBox.Critical, title, text)

    def warning_box(self, title, text):
        """
            Display a warning box

            Arguments:
                title: The title of the warning box
                text: The text of the warning box

            Returns: None
        """
        logger.debug("Displaying Warning Box: %s" % text)
        self._exec_message_box(QtWidgets.QMessageBox.Warning, title, text)

    def message_box(self, title, text):
        """
            Display a message box

            Arguments:
                title: The title of the message box
                text: The text of the message box

            Returns: None
        """
        logger.debug("Displaying Message Box: %s" % text)
        self._exec_message_box(QtWidgets.QMessageBox.Information, title, text)

    def question_box(self, title, text):
        """
            Ask a Yes/No question (Yes is the default).

            Returns:
                bool: True if the user clicked Yes.
        """
        result = self._exec_message_box(
            QtWidgets.QMessageBox.Question, title, text,
            QtWidgets.QMessageBox.Yes | QtWidgets.QMessageBox.No, QtWidgets.QMessageBox.Yes,
        )
        return result == QtWidgets.QMessageBox.Yes

    def is_busy(self):
        """
            True while background work that references this window is still running.
        """
        submit_thread = getattr(self, "_submit_thread", None)
        try:
            submit_running = submit_thread is not None and submit_thread.isRunning()
        except RuntimeError:  # C++ object already deleted
            submit_running = False
        fetch_thread = getattr(self, "_deadline_fetch_thread", None)
        try:
            fetch_running = fetch_thread is not None and fetch_thread.isRunning()
        except RuntimeError:
            fetch_running = False
        return self._busy_count > 0 or submit_running or fetch_running

    def closeEvent(self, event):
        """
            Refuse to close while a worker thread is running: destroying a running QThread,
            or the widgets its signals update, aborts the whole Python/Qt process.
            The window honours an ignored close event.
        """
        # Loading the Deadline lists only takes a moment: wait for it rather than refuse.
        fetch_thread = getattr(self, "_deadline_fetch_thread", None)
        if fetch_thread is not None and fetch_thread.isRunning():
            fetch_thread.wait(3000)
        if self.is_busy():
            self.warning_box(
                "Please wait",
                "Still working (submitting to Deadline, generating manifests or loading Deadline pools).\n"
                "Close the window once it has finished.",
            )
            event.ignore()
            return
        # Deadline jobs: write any pending comment tags, stop asking Deadline
        self.flush_job_tags(force=True)
        if self._deadline_monitor is not None:
            self._deadline_monitor.stop()
            self._deadline_monitor = None
        # A local render carries on in After Effects; just stop following it
        for name in ("_render_monitor", "_finished_render_monitor"):
            monitor = getattr(self, name, None)
            if monitor is not None:
                monitor.stop()
                setattr(self, name, None)
        self.save_ui_state()
        super(AppDialog, self).closeEvent(event)

    def toggle_buttons(self, state=True):
        """
            Toggle the buttons to be enabled or disabled

            Arguments:
                state: Whether to enable or disable the buttons

            Returns: None
        """
        # Stay locked while a local render is being followed
        if state and getattr(self, "_render_monitor", None) is not None:
            state = False
        self.ui.applyButton.setEnabled(state)
        self.ui.addButton.setEnabled(state)
        self.ui.submitButton.setEnabled(state)
        self.ui.renderButton.setEnabled(state)
        self.ui.refreshButton.setEnabled(state)
        self.ui.clearButton.setEnabled(state)
        # Lock the table too: rows are addressed by index while work runs in the background.
        # (Locked rather than disabled, so the status colours and spinners stay visible.)
        self.ui.compTableWidget.set_locked(not state)

    #########################
    # Propagation Methods
    #########################
    def _snapshot_selection_for_combo(self):
        """
            Capture selected rows before combo interaction mutates table selection.
        """
        self._active_combo_selection_rows = self._get_selected_rows()

    def _effective_selected_rows(self, source_row, preferred_rows=None):
        """
            Resolve selected rows using preferred rows for interaction-specific propagation.

            Arguments:
                source_row: The row to select from
                preferred_rows: The preferred rows to select from

            Returns:
                list: The effective selected rows
        """
        preferred_rows = sorted(preferred_rows or [])
        if len(preferred_rows) > 1 and source_row in preferred_rows:
            return preferred_rows

        current_rows = self._get_selected_rows()
        if len(current_rows) > 1 and source_row in current_rows:
            return current_rows

        fallback_rows = list(current_rows)
        if source_row >= 0 and source_row not in fallback_rows:
            fallback_rows.append(source_row)
        return sorted(fallback_rows)

    def _get_selected_rows(self):
        """
            Return selected row indices as a sorted list.

            Returns:
                list: Sorted list of selected row indices.
        """
        selection_model = self.ui.compTableWidget.selectionModel()
        if selection_model is not None:
            return sorted({idx.row() for idx in selection_model.selectedRows()})

        rows = {idx.row() for idx in self.ui.compTableWidget.selectedIndexes()}
        return sorted(rows)

    def _restore_selected_rows(self, rows):
        """
            Re-apply row selection after combo edits that alter table selection.

            Arguments:
                rows: The rows to restore selection from
        """
        table = self.ui.compTableWidget
        valid_rows = sorted({row for row in (rows or []) if 0 <= row < table.rowCount()})
        if not valid_rows:
            return

        last_col = max(0, table.columnCount() - 1)
        was_blocked = table.blockSignals(True)
        try:
            table.clearSelection()
            for row in valid_rows:
                row_range = QtWidgets.QTableWidgetSelectionRange(row, 0, row, last_col)
                table.setRangeSelected(row_range, True)
        finally:
            table.blockSignals(was_blocked)

    def _restore_selected_rows_deferred(self, rows):
        """Restore selection after combo popup/focus handling completes."""
        rows_to_restore = list(rows or [])
        QtCore.QTimer.singleShot(0, lambda: self._restore_selected_rows(rows_to_restore))

    def _propagate_cell_change(self, source_row, col, apply_fn, preferred_rows=None):
        """
            Propagate a cell edit to all selected rows in the same column.
            `apply_fn(target_row)` applies the value to one target row.

            Arguments:
                source_row: The row to propagate cell edit to.
                apply_fn: Function to apply the cell edit to `source_row`.

            Returns:
                None
        """
        if self._is_propagating_table_edit:
            return

        selected_rows = [row for row in self._effective_selected_rows(source_row, preferred_rows=preferred_rows)
                         if not self.is_row_finished(row)]

        # Only propagate when editing a selected row and multi-row selection exists.
        if len(selected_rows) <= 1 or source_row not in selected_rows:
            return

        self._is_propagating_table_edit = True
        try:
            for row in selected_rows:
                if row == source_row:
                    continue
                apply_fn(row)
        finally:
            self._is_propagating_table_edit = False

    def _on_line_edit_edited(self, source_widget, value_text, col):
        """
            Handle line edit edits and propagate changes to selected rows.

            Arguments:
                col: The column to propagate cell edit to.
                value_text: The value to edit.
        """
        source_row = self._row_for_cell_widget(source_widget)
        if source_row < 0:
            return

        def _apply(row):
            line_edit = self.ui.compTableWidget.cellWidget(row, col)
            if line_edit is not None:
                line_edit.setText(value_text)

        self._propagate_cell_change(source_row, col, _apply)

    def _row_for_cell_widget(self, widget):
        """
            Resolve current row for a cell widget.

            Arguments:
                widget: The cell widget to resolve.

            Returns:
                int: The row index of the cell widget, or -1 if not found.
        """
        table = self.ui.compTableWidget
        for row in range(table.rowCount()):
            for col in self.WIDGET_COLUMNS:
                if table.cellWidget(row, col) is widget:
                    return row
        return -1

    def _on_combo_changed_propagate(self, source_widget, value_text, col):
        """
            Propagate combo value in `col` from the edited row to other selected rows.

            Arguments:
                source_widget: The cell widget to edit.
                value_text: The value to edit.
                col: The column to propagate cell edit to.
        """
        if self._is_propagating_table_edit:
            return

        source_row = self._row_for_cell_widget(source_widget)
        if source_row < 0:
            return

        def _apply(row):
            """
                Apply `value_text` to `row`.
            """
            combo = self.ui.compTableWidget.cellWidget(row, col)
            if combo is None:
                return

            idx = combo.findText(value_text)
            if idx >= 0 and combo.currentIndex() != idx:
                combo.setCurrentIndex(idx)

        rows_to_restore = list(self._active_combo_selection_rows or [])
        if source_row not in rows_to_restore:
            rows_to_restore.append(source_row)
        rows_to_restore = sorted(set(rows_to_restore))

        self._propagate_cell_change(
            source_row,
            col,
            _apply,
            preferred_rows=rows_to_restore,
        )

        # Keep the original multi-row selection visible after combo commit.
        self._restore_selected_rows_deferred(rows_to_restore)
        self._active_combo_selection_rows = []

    def _on_table_item_changed(self, item):
        """
            Handle table item changes and propagate changes to selected rows.

            Arguments:
                item: The item that was changed.

            Returns:
                None
        """

        if self._is_propagating_table_edit:
            return

        col = item.column()
        # TODO: Make Sure to check this each time the columns change
        # Checkbox columns are QTableWidgetItem-based (Include, Publish)
        if col not in (self.COL_INCLUDE, self.COL_PUBLISH):
            return

        state = item.checkState()
        source_row = item.row()

        def _apply(row):
            target = self.ui.compTableWidget.item(row, col)
            if target is not None:
                target.setCheckState(state)

        self._propagate_cell_change(source_row, col, _apply)
    #####################################################################################################
    # Events
    #####################################################################################################
    def eventFilter(self, obj, event):
        """
        Event filter to handle specific events for QComboBox and QWheelEvent.

        Arguments:
            obj: The object that received the event.
            event: The event that was received.
        Returns:
            bool: True if the event is handled, False otherwise.
        """
        if obj is self.ui.compTableWidget.viewport() and event.type() == QtCore.QEvent.Resize:
            self.ui.emptyStateLabel.resize(obj.size())
        if isinstance(obj, QtWidgets.QComboBox):
            if event.type() == QtCore.QEvent.MouseButtonPress:
                # Snapshot selection before the combo interaction can change row selection.
                self._snapshot_selection_for_combo()
            if event.type() == QtCore.QEvent.Wheel:
                return True  # Ignore the wheel event
        return super(AppDialog, self).eventFilter(obj, event)

    ####################################################################################################
    # Context Menu Actions
    ####################################################################################################
    def get_row_from_cursor(self):
        """
            Get the row under the mouse cursor

            Arguments:
                None
            Returns:
                int: The row under the mouse cursor
        """

        # The row that was right-clicked (recorded when the menu opened). Reading the cursor
        # now would give the row under the menu item, not the one clicked.
        current_row = getattr(self.ui, "contextMenuRow", -1)
        if current_row is None or current_row < 0:
            pos = QtGui.QCursor.pos()
            table_pos = self.ui.compTableWidget.viewport().mapFromGlobal(pos)
            current_row = self.ui.compTableWidget.rowAt(table_pos.y())

        logger.debug("Returning Current Row: %s" % current_row)
        return current_row

    def jump_to_comp(self):
        """
            Open the right-clicked row's comp in the viewer.
        """
        row = self.get_row_from_cursor()
        item = self.row_item(row) if row >= 0 else None
        if item is None:
            return
        try:
            self.session.open_comp(item["compId"])
        except base.HostError as e:
            self.show_hint("Could not open the comp: %s" % e)

    def remove_comp(self):
        """
            Remove the right-clicked comp from the render queue and the table
        """
        row = self.get_row_from_cursor()
        if row == -1:
            return
        self._remove_rows([row])

    def remove_selected_comps(self):
        """
            Remove the selected comps from the render queue
        """
        rows = [row for row in self._get_selected_rows() if not self.ui.compTableWidget.isRowHidden(row)]
        if not rows:
            self.alert_box("No comps selected", "Please select some comps to remove")
            return
        self._remove_rows(rows)

    def _remove_rows(self, rows):
        locators = [loc for loc in (self.row_locator(row) for row in rows) if loc]
        try:
            self.session.remove(locators)
        except base.HostError as e:
            self.alert_box("Remove", "After Effects could not remove the items:\n\n%s" % e)
        self.create_table_entries()

    def match_selected_to_current_row(self):
        """
            Match the selected rows to the row under the mouse cursor

            Returns:
                None
        """

        current_row = self.get_row_from_cursor()

        # Get current options for the current row
        current_frame_range = self.ui.compTableWidget.cellWidget(current_row, 3).currentText()

        current_frame_range_text = ""
        if current_frame_range == self.CUSTOM_TEXT or current_frame_range == self.SINGLE_FRAME_TEXT:
            current_frame_range_text = self.ui.compTableWidget.cellWidget(current_row, 2).text()

        current_render_format = self.ui.compTableWidget.cellWidget(current_row, 4).currentText()
        current_include = self.ui.compTableWidget.item(current_row, self.COL_INCLUDE).checkState()

        # Get the selected rows
        selected_rows = self.ui.compTableWidget.selectionModel().selectedRows()

        # Check if any rows are selected
        if not selected_rows:
            self.alert_box("No comps selected", "Please select some comps to apply the changes to")
            return

        logger.debug("Updating selected rows to match current row: %s" % current_row)
        # Apply the changes to the selected rows
        if self.is_row_finished(current_row):
            return
        for row in selected_rows:
            if self.is_row_finished(row.row()) or self.ui.compTableWidget.isRowHidden(row.row()):
                continue
            if row.row() != current_row:  # Avoid self-updating
                logger.debug("Updating row: %s" % row.row())
                # Set the frame range
                frame_range = self.ui.compTableWidget.cellWidget(row.row(), 3)
                frame_range.setCurrentIndex(frame_range.findText(current_frame_range))

                # Set the frame range text
                if current_frame_range == self.CUSTOM_TEXT or current_frame_range == self.SINGLE_FRAME_TEXT:
                    frame_range_text = self.ui.compTableWidget.cellWidget(row.row(), 2)
                    frame_range_text.setText(current_frame_range_text)

                # Set the render format
                render_format = self.ui.compTableWidget.cellWidget(row.row(), 4)
                render_format.setCurrentIndex(render_format.findText(current_render_format))

                # Set the include checkbox
                include = self.ui.compTableWidget.item(row.row(), self.COL_INCLUDE)
                include.setCheckState(current_include)

    ####################################################################################################
    # Publishing (AYON): product type, variant, Publish tick and the context each item publishes to
    ####################################################################################################
    def _add_publish_cells(self, row, item):
        """Publish, Product Type, Variant, Publish To and Task for an editable row."""
        table = self.ui.compTableWidget
        key = self.row_key(row)
        state = self._instance_state.get(item["compId"]) or {}

        # Where it publishes: the instance's picked context, or the comp name's (naming rules)
        if state and state.get("contextSource") == naming.PICKED:
            context = naming.PublishContext(state.get("folderPath"), state.get("task"), naming.PICKED, "")
        else:
            try:
                context = self.session.publish_context(item)
            except Exception as e:
                logger.warning("Could not work out where %s publishes to: %s", item["comp"]["name"], e)
                context = naming.PublishContext(None, None, naming.WORKFILE, str(e))
        self._row_contexts[key] = {"folder_path": context.folder_path, "task": context.task,
                                   "source": context.source, "message": context.message}

        publish = QtWidgets.QTableWidgetItem()
        active = state["active"] if state else self.session.default_publish()
        publish.setCheckState(QtCore.Qt.Checked if active else QtCore.Qt.Unchecked)
        publish.setToolTip("Publish this item's render with CookBook on the farm once it's rendered")
        table.setItem(row, self.COL_PUBLISH, publish)

        product = QtWidgets.QComboBox()
        product.setFocusPolicy(QtCore.Qt.StrongFocus)
        product.installEventFilter(self)
        product.setToolTip("The product type to publish as")
        for product_type, label in self.session.product_types():
            product.addItem(label, product_type)
        index = product.findData(state.get("productType")) if state else -1
        product.setCurrentIndex(max(index, 0))
        table.setCellWidget(row, self.COL_PRODUCT, product)
        product.currentTextChanged.connect(
            lambda text, w=product, c=self.COL_PRODUCT: self._on_combo_changed_propagate(w, text, c))

        variant = QtWidgets.QLineEdit(state.get("variant") or "Main")
        variant.setToolTip("The variant (used by product names that have one)")
        table.setCellWidget(row, self.COL_VARIANT, variant)
        variant.textEdited.connect(lambda text, w=variant, c=self.COL_VARIANT: self._on_line_edit_edited(w, text, c))

        target = QtWidgets.QPushButton()
        target.setFlat(True)
        target.setStyleSheet("text-align: left; padding-left: 6px;")
        target.clicked.connect(lambda *_, k=key: self.pick_publish_context(self.row_for_key(k)))
        table.setCellWidget(row, self.COL_CONTEXT, target)

        task = QtWidgets.QComboBox()
        task.setFocusPolicy(QtCore.Qt.StrongFocus)
        task.installEventFilter(self)
        task.setToolTip("The task the item publishes to")
        table.setCellWidget(row, self.COL_TASK, task)
        self._show_row_context(row)
        task.currentTextChanged.connect(lambda text, k=key: self._on_task_changed(k, text))
        task.currentTextChanged.connect(
            lambda text, w=task, c=self.COL_TASK: self._on_combo_changed_propagate(w, text, c))

    def tasks_for(self, folder_path):
        if not folder_path:
            return []
        if folder_path not in self._folder_tasks:
            try:
                self._folder_tasks[folder_path] = self.session.folder_tasks(folder_path)
            except Exception as e:
                logger.warning("Could not list the tasks of %s: %s", folder_path, e)
                self._folder_tasks[folder_path] = []
        return self._folder_tasks[folder_path]

    def _show_row_context(self, row):
        """Show a row's context in its Publish To and Task cells."""
        table = self.ui.compTableWidget
        key = self.row_key(row)
        context = self._row_contexts.get(key) or {}
        folder_path = context.get("folder_path")
        target = table.cellWidget(row, self.COL_CONTEXT)
        if isinstance(target, QtWidgets.QPushButton):
            name = folder_path.rsplit("/", 1)[-1] if folder_path else "Pick…"
            source = {naming.NAMING: "from the comp name", naming.PICKED: "picked",
                      naming.WORKFILE: "the work file's"}.get(context.get("source"), "")
            target.setText(("⚠ " if context.get("message") else "") + name)
            target.setToolTip("%s\n%s%s\nClick to publish somewhere else" % (
                folder_path or "No folder", source, ("\n" + context["message"]) if context.get("message") else ""))
        task = table.cellWidget(row, self.COL_TASK)
        if isinstance(task, QtWidgets.QComboBox):
            was_blocked = task.blockSignals(True)
            try:
                task.clear()
                tasks = self.tasks_for(folder_path)
                task.addItems(tasks)
                if context.get("task") in tasks:
                    task.setCurrentText(context["task"])
                else:
                    task.setCurrentIndex(-1)
                    if hasattr(task, "setPlaceholderText"):  # Qt 5.15+
                        task.setPlaceholderText("Pick a task")
            finally:
                task.blockSignals(was_blocked)

    def _on_task_changed(self, key, task):
        context = self._row_contexts.get(key)
        if context is None or not task or task == context.get("task"):
            return
        context.update(task=task, source=naming.PICKED, message="")
        self._show_row_context(self.row_for_key(key))

    def set_row_context(self, row, folder_path, task):
        """Publish a row to a picked folder and task."""
        key = self.row_key(row)
        if key is None or self.is_row_finished(row):
            return
        self._row_contexts[key] = {"folder_path": folder_path, "task": task, "source": naming.PICKED, "message": ""}
        self._show_row_context(row)

    def pick_publish_context(self, row):
        """Pick where the row (and the other selected rows) publish to."""
        if row < 0:
            return
        context = self._row_contexts.get(self.row_key(row)) or {}
        picker = ContextPicker(self.session, context.get("folder_path"), context.get("task"),
                               parent=self.dialog_parent())
        self.style_popup(picker)
        picker.setWindowModality(QtCore.Qt.WindowModal)
        try:
            if picker.exec_() != QtWidgets.QDialog.Accepted:
                return
            folder_path, task = picker.selected()
        finally:
            picker.deleteLater()
        rows = [r for r in self._get_selected_rows() if not self.is_row_finished(r)]
        for target in (rows if row in rows else [row]):
            self.set_row_context(target, folder_path, task)

    def row_publish_settings(self, row):
        """A row's publishing settings, for the session (services/publish.instance_spec)."""
        table = self.ui.compTableWidget
        publish = table.item(row, self.COL_PUBLISH)
        product = table.cellWidget(row, self.COL_PRODUCT)
        variant = table.cellWidget(row, self.COL_VARIANT)
        context = self._row_contexts.get(self.row_key(row)) or {}
        return {
            "publish": publish is not None and publish.checkState() == QtCore.Qt.Checked,
            "product_type": product.currentData() if isinstance(product, QtWidgets.QComboBox) else None,
            "variant": variant.text() if isinstance(variant, QtWidgets.QLineEdit) else "",
            "folder_path": context.get("folder_path"),
            "task": context.get("task"),
            "context_source": context.get("source"),
        }

    def sync_publish_rows(self, rows):
        """
            Store the rows' publish settings in the project. Returns {row key: result}, or
            None when publishing isn't available or failed as a whole.
        """
        if not self.session.can_publish or not rows:
            return None
        try:
            results = self.session.sync_publish(rows)
        except Exception as e:
            logger.error(traceback.format_exc())
            self.show_hint("Could not store the publish settings: %s" % e, ms=30000)
            return None
        for key, result in results.items():
            context = result.get("context")
            if context is not None and key in self._row_contexts:
                self._row_contexts[key].update(folder_path=context.folder_path, task=context.task,
                                               source=context.source, message=context.message)
                self._show_row_context(self.row_for_key(key))
        return results

    def _show_finished_publish_info(self, row, item):
        """On a finished row, show what it publishes as (from its stored publish settings)."""
        state = self._instance_state.get(item["compId"]) if self.session.can_publish else None
        if not state:
            return
        table = self.ui.compTableWidget
        cells = ((self.COL_PUBLISH, "✓" if state.get("active") else ""),
                 (self.COL_PRODUCT, state.get("productType") or ""), (self.COL_VARIANT, state.get("variant") or ""),
                 (self.COL_CONTEXT, (state.get("folderPath") or "").rsplit("/", 1)[-1]),
                 (self.COL_TASK, state.get("task") or ""))
        for column, text in cells:
            cell = QtWidgets.QTableWidgetItem(text)
            cell.setFlags(QtCore.Qt.ItemIsEnabled | QtCore.Qt.ItemIsSelectable)
            cell.setForeground(QtGui.QBrush(QtGui.QColor(self.FINISHED_TEXT_COLOUR)))
            cell.setToolTip("Publishes as %s to %s / %s" % (state.get("productName"), state.get("folderPath"),
                                                             state.get("task")))
            table.setItem(row, column, cell)


    ####################################################################################################
    # Context Manager
    ####################################################################################################
    #####################################################################################################
    # Progress Bar
    #####################################################################################################

    def show_progress_bar(self, format_text=None, max=100, primary=True):
        """
            Show the progress bar. Per-row steps go in the rows' status cells (set_row_status).

            Arguments:
                format_text: The text to display on the progress bar
                primary: Kept for compatibility; there is only one bar now.
        """
        if not primary:
            return
        self.ui.progressBar.setVisible(True)
        self.ui.progressBar.setMaximum(max)
        self.ui.progressBar.setValue(0)
        if format_text:
            self.ui.progressBar.setFormat(f"{format_text}  ·  %p%")

    def hide_progress_bar(self, primary=True):
        """
            Hide the progress bar
        """
        if not primary:
            return
        self.ui.progressBar.setVisible(False)
        self.ui.progressBar.setValue(0)
        self.ui.progressBar.setFormat("%p%")

    def update_progress_bar(self, value, primary=True):
        """
            Update the progress bar
            Arguments:
                value: The value to set the progress bar to
        """
        if primary:
            self.ui.progressBar.setValue(value)

    def update_progress_bar_format(self, format_text, primary=True):
        """
            Update the progress bar format
            Arguments:
                format_text: The text to display on the progress bar
        """
        if primary:
            self.ui.progressBar.setFormat(f"{format_text}  ·  %p%")

    ######################################################################################################
    # Deadline
    ######################################################################################################
    # Deadline Settings
    def get_deadline_settings(self):
        """
            Get the current Deadline settings from the UI

            Arguments:
                None

            Returns:
                dict: A dictionary containing the current Deadline settings
        """
        try:
            # Get required settings first to ensure they are always set and replace with defaults
            # if inputs arnt valid

            priority = self.ui.deadline_priority.text()
            if priority == '':
                priority = self.deadline_defaults['priority']

            group = self.ui.deadline_group.currentText()
            if group == '':
                group = self.deadline_defaults['group']

            chunk_size = self.ui.deadline_frames_per_task.text()
            if not chunk_size or not chunk_size.isdigit() or int(chunk_size) < 1:
                chunk_size = self.deadline_defaults['frames_per_task']

            task_timeout_minutes = self.ui.deadline_task_timeout.text()
            if task_timeout_minutes == '':
                task_timeout_minutes = self.deadline_defaults['task_timeout_minutes']

            concurrent_tasks = self.ui.deadline_concurrent_tasks.text()
            if concurrent_tasks == '':
                concurrent_tasks = self.deadline_defaults['concurrent_tasks']


            deadline_settings = {
                'priority': priority,
                'pool': self.ui.deadline_pool.currentText(),
                'secondary_pool': self.ui.deadline_secondary_pool.currentText(),
                'group': group,
                'chunk_size': chunk_size,
                'frame_list': self.ui.deadline_frame_list.text(),
                'submit_scene': self.ui.deadline_submit_project_file_with_job.isChecked(),
                'override_frame_list': self.ui.deadline_use_frame_list_from_comp.isChecked(),
                'task_timeout_minutes': task_timeout_minutes,
                'concurrent_tasks': concurrent_tasks,
                'limit_groups': self.ui.deadline_limits.get_text(),
                'machine_list': self.ui.deadline_machine_list.get_text(),
                'machine_limit': self.ui.deadline_machine_limit.text() or self.deadline_defaults.get('machine_limit', ''),
                'submit_allow_list_as_deny_list': self.ui.deadline_machine_list_deny.isChecked(),
                'submit_suspended': self.ui.deadline_submit_as_suspended.isChecked(),
                'submit_entire_render_queue': self.ui.deadline_submit_entire_render_queue.isChecked(),
                'multi_machine': self.ui.deadline_multi_machine_rendering.isChecked(),
                'multi_machine_tasks': self.ui.deadline_multi_machine_number_of_machines.get_value(),
                'file_size': self.ui.deadline_minimum_file_size.get_value(),
                'delete_files': self.ui.deadline_delete_files_under_minimum_size.isChecked(),
                'memory_management': self.ui.deadline_enable_memory_management.isChecked(),
                'image_cache_percentage': self.ui.deadline_image_cache.get_value(),
                'max_memory_percentage': self.ui.deadline_maximum_memory.get_value(),
                'use_comp_frame_list': self.ui.deadline_use_frame_list_from_comp.isChecked(),
                'first_and_last': self.ui.deadline_render_first_and_last_frames.isChecked(),
                'missing_layers': self.ui.deadline_ignore_missing_layer_dependencies.isChecked(),
                'missing_effects': self.ui.deadline_ignore_missing_effect_references.isChecked(),
                'fail_on_warnings': self.ui.deadline_fail_on_warning_messages.isChecked(),
                'local_rendering': self.ui.deadline_enable_local_rendering.isChecked(),
                'include_output_path': self.ui.deadline_include_output_file_path.isChecked(),
                'fail_on_existing_ae_process': self.ui.deadline_fail_on_existing_ae_process.isChecked(),
                'fail_on_missing_file': self.ui.deadline_fail_on_missing_output.isChecked(),
                'override_fail_on_existing_ae_process': self.ui.deadline_override_fail_on_existing_ae_process.isChecked(),
                'ignore_gpu_acceleration_warning': self.ui.deadline_ignore_gpu_acceleration_warning.isChecked(),
                'multi_process': self.ui.deadline_multi_process_rendering.isChecked(),
                'export_as_xml': self.ui.deadline_export_xml_project_file.isChecked(),
                'delete_tmp_xml': self.ui.deadline_delete_xml_file_after_export.isChecked(),
                'missing_footage': self.ui.deadline_continue_on_missing_footage.isChecked(),
                'job_dependencies': self.ui.deadline_dependencies.get_text(),
                'on_job_complete': self.ui.deadline_on_job_complete.currentText(),
                'comment': self.ui.deadline_comment.text(),
                'group_submissions' : self.ui.deadline_group_submissions.isChecked(),
            }

            return deadline_settings

        except Exception as e:
            logger.error(f"Failed to get Deadline settings: {e}")
            error = traceback.format_exc()
            logger.error(error)
            return None

    def populate_deadline_settings(self, wait=False):
        """
            Fill the pool and group lists and apply the defaults and saved settings, once.

            Uses the lists the background fetch loaded (start_deadline_list_fetch). If that is
            still running: return and let it finish (wait=False, e.g. opening the panel), or wait
            for it (wait=True, e.g. submitting). Without a fetch result, query Deadline now.
        """
        if self.deadline_settings_initialized:
            return

        fetch_thread = self._deadline_fetch_thread
        if fetch_thread is not None and fetch_thread.isRunning():
            if not wait:
                return
            fetch_thread.wait()

        logger.debug("Populating Deadline settings")
        result = self._deadline_fetch_result
        if result is None:
            result = {"pools": self.get_pool_list(), "groups": self.get_group_list()}

        # Populate the UI with the pools and groups
        self.ui.deadline_pool.addItems(result["pools"])
        self.ui.deadline_secondary_pool.addItems(result["pools"])
        self.ui.deadline_group.addItems(result["groups"])
        self.ui.deadline_on_job_complete.addItems(self.deadline_defaults["on_job_complete"])

        self.deadline_settings_initialized = True
        logger.debug("Deadline settings populated")

        self.set_deadline_defaults()

        settings = self.load_deadline_qsettings()
        self.apply_deadline_qsettings_to_ui(settings)
        self.update_deadline_summary()

    def start_deadline_list_fetch(self):
        """
            Load the Deadline pool and group lists in a worker thread (deadlinecommand can take
            a few seconds), then fill the UI on the GUI thread.
        """
        if self.deadline_settings_initialized or self._deadline_fetch_thread is not None:
            return

        log = self.thread_log
        holder = {}

        def _fetch():
            # Worker thread: subprocess only, no widgets, thread-safe logging
            holder["pools"] = self.parse_non_empty_lines(self.call_deadline_command(["-Pools"], log=log))
            holder["groups"] = self.parse_non_empty_lines(self.call_deadline_command(["-Groups"], log=log))

        self._deadline_fetch_holder = holder
        self._deadline_fetch_thread = QtCore.QThread(self)
        self._deadline_fetch_worker = _CallableWorker(_fetch)
        self._deadline_fetch_worker.moveToThread(self._deadline_fetch_thread)
        self._deadline_fetch_thread.started.connect(self._deadline_fetch_worker.run)
        # Direct: QThread.quit is thread-safe, and a queued quit would never arrive while
        # closeEvent blocks the GUI thread in wait()
        self._deadline_fetch_worker.finished.connect(self._deadline_fetch_thread.quit, QtCore.Qt.DirectConnection)
        self._deadline_fetch_worker.finished.connect(self._deadline_fetch_worker.deleteLater)
        # Bound method of this widget: queued to the GUI thread
        self._deadline_fetch_thread.finished.connect(self._on_deadline_lists_fetched)
        self._deadline_fetch_thread.start()

    def _on_deadline_lists_fetched(self):
        holder = getattr(self, "_deadline_fetch_holder", {})
        if "pools" in holder and "groups" in holder:
            self._deadline_fetch_result = {"pools": holder["pools"], "groups": holder["groups"]}
        if self._deadline_fetch_thread is not None:
            self._deadline_fetch_thread.wait()
            self._deadline_fetch_thread.deleteLater()
            self._deadline_fetch_thread = None
        self._deadline_fetch_worker = None
        self.populate_deadline_settings()

    # Deadline Command Line Tool
    @staticmethod
    def get_deadline_command():
        """
            Get the Deadline command line tool path.
            This method checks the DEADLINE_PATH environment variable and the default installation path for Deadline.

            Returns:
                str: The path to the Deadline command line tool.
        """
        deadlineBin = ""
        try:
            deadlineBin = os.environ['DEADLINE_PATH']
        except KeyError:
            # if the error is a key error it means that DEADLINE_PATH is not set. however Deadline command may be in the PATH or on OSX it could be in the file /Users/Shared/Thinkbox/DEADLINE_PATH
            pass

        # On OSX, we look for the DEADLINE_PATH file if the environment variable does not exist.
        if deadlineBin == "" and os.path.exists("/Users/Shared/Thinkbox/DEADLINE_PATH"):
            with open("/Users/Shared/Thinkbox/DEADLINE_PATH") as f:
                deadlineBin = f.read().strip()

        deadlineCommand = os.path.join(deadlineBin, "deadlinecommand")

        return deadlineCommand

    DEADLINE_COMMAND_TIMEOUT = 60

    def call_deadline_command(self, arguments, hideWindow=True, readStdout=True, log=None):
        """
        Calls the Deadline command with specified arguments.

        Args:
            arguments (list): List of arguments to pass to the Deadline command.
            hideWindow (bool): Whether to hide the command window (Windows only).
            readStdout (bool): Whether to read the standard output.
            log: Logger to use; pass AppDialog.thread_log from a worker thread.

        Returns:
            str: The standard output from the command if readStdout is True.
        """
        log = log or logger
        deadlineCommand = self.get_deadline_command()
        if not deadlineCommand:
            log.error("Deadline command not found.")
            return ""

        startupinfo = None
        creationflags = 0
        if os.name == 'nt' and hideWindow:
            startupinfo = subprocess.STARTUPINFO()
            startupinfo.dwFlags |= subprocess.STARTF_USESHOWWINDOW
            creationflags = getattr(subprocess, "CREATE_NO_WINDOW", 0x08000000)

        try:
            log.debug("Calling Deadline command: %s %s" % (deadlineCommand, arguments))
            # Timeout so an unreachable repository can't freeze the UI (this runs on the GUI thread).
            result = subprocess.run(
                [deadlineCommand] + arguments,
                startupinfo=startupinfo,
                creationflags=creationflags,
                capture_output=readStdout,
                text=True,
                timeout=self.DEADLINE_COMMAND_TIMEOUT,
            )
            if result.returncode != 0:
                log.warning("deadlinecommand %s exited with %s: %s" % (arguments, result.returncode, result.stderr))
            if readStdout:
                return result.stdout or ""
        except subprocess.TimeoutExpired:
            log.error("deadlinecommand %s timed out after %ss" % (arguments, self.DEADLINE_COMMAND_TIMEOUT))
        except Exception as e:
            log.error(f"Failed to execute Deadline command: {e}")
        # Callers parse the output, so never hand back None.
        return ""

    ####################################
    # QSettings Functions
    ###################################
    def save_deadline_qsettings(self):
        """
            Save the Deadline settings to a QSettings file.
        """
        scene_name = self.get_scene_name(sanitize= True)
        settings = self.get_deadline_settings()
        qsettings = QtCore.QSettings("Territory", "AfterEffectsDeadlineSubmission")
        qsettings.setValue(f"deadline_settings/{scene_name}", settings)

    def load_deadline_qsettings(self):
        """
            Load the Deadline settings from a QSettings file.
        """
        scene_name = self.get_scene_name(sanitize=True)
        qsettings = QtCore.QSettings("Territory", "AfterEffectsDeadlineSubmission")
        settings = qsettings.value(f"deadline_settings/{scene_name}")

        return settings

    def apply_deadline_qsettings_to_ui(self, settings):
        """
            Apply the loaded QSettings to the UI elements.
            Any settings in the ignore list will not be set

            Arguments:
                settings (QSettings): The loaded QSettings object.
        """
        if not settings:
            return

        # QSettings can return numeric values for saved text fields.
        # Ensure UI text-based widgets always receive strings.
        to_text = lambda v: "" if v is None else str(v)

        setters = {
            "priority": lambda v: self.ui.deadline_priority.setText(to_text(v)),
            "pool": lambda v: self.ui.deadline_pool.setCurrentText(to_text(v)),
            "secondary_pool": lambda v: self.ui.deadline_secondary_pool.setCurrentText(to_text(v)),
            "group": lambda v: self.ui.deadline_group.setCurrentText(to_text(v)),
            "on_job_complete": lambda v: self.ui.deadline_on_job_complete.setCurrentText(to_text(v)),
            "chunk_size": lambda v: self.ui.deadline_frames_per_task.setText(to_text(v)),
            "frame_list": lambda v: self.ui.deadline_frame_list.setText(to_text(v)),
            "submit_scene": lambda v: self.ui.deadline_submit_project_file_with_job.setChecked(v),
            "override_frame_list": lambda v: self.ui.deadline_use_frame_list_from_comp.setChecked(v),
            "task_timeout_minutes": lambda v: self.ui.deadline_task_timeout.setText(to_text(v)),
            "concurrent_tasks": lambda v: self.ui.deadline_concurrent_tasks.setText(to_text(v)),
            "limit_groups": lambda v: self.ui.deadline_limits.set_text(v),
            "machine_list": lambda v: self.ui.deadline_machine_list.set_text(v),
            "submit_allow_list_as_deny_list": lambda v: self.ui.deadline_machine_list_deny.setChecked(v),
            "submit_suspended": lambda v: self.ui.deadline_submit_as_suspended.setChecked(v),
            "submit_entire_render_queue": lambda v: self.ui.deadline_submit_entire_render_queue.setChecked(v),
            "multi_machine": lambda v: self.ui.deadline_multi_machine_rendering.setChecked(v),
            "multi_machine_tasks": lambda v: self.ui.deadline_multi_machine_number_of_machines.set_value(v),
            "file_size": lambda v: self.ui.deadline_minimum_file_size.set_value(v),
            "delete_files": lambda v: self.ui.deadline_delete_files_under_minimum_size.setChecked(v),
            "memory_management": lambda v: self.ui.deadline_enable_memory_management.setChecked(v),
            "image_cache_percentage": lambda v: self.ui.deadline_image_cache.set_value(v),
            "max_memory_percentage": lambda v: self.ui.deadline_maximum_memory.set_value(v),
            "use_comp_frame_list": lambda v: self.ui.deadline_use_frame_list_from_comp.setChecked(v),
            "first_and_last": lambda v: self.ui.deadline_render_first_and_last_frames.setChecked(v),
            "missing_layers": lambda v: self.ui.deadline_ignore_missing_layer_dependencies.setChecked(v),
            "missing_effects": lambda v: self.ui.deadline_ignore_missing_effect_references.setChecked(v),
            "fail_on_warnings": lambda v: self.ui.deadline_fail_on_warning_messages.setChecked(v),
            "local_rendering": lambda v: self.ui.deadline_enable_local_rendering.setChecked(v),
            "include_output_path": lambda v: self.ui.deadline_include_output_file_path.setChecked(v),
            "fail_on_existing_ae_process": lambda v: self.ui.deadline_fail_on_existing_ae_process.setChecked(v),
            "fail_on_missing_file": lambda v: self.ui.deadline_fail_on_missing_output.setChecked(v),
            "override_fail_on_existing_ae_process": lambda v: self.ui.deadline_override_fail_on_existing_ae_process.setChecked(v),
            "ignore_gpu_acceleration_warning": lambda v: self.ui.deadline_ignore_gpu_acceleration_warning.setChecked(v),
            "multi_process": lambda v: self.ui.deadline_multi_process_rendering.setChecked(v),
            "export_as_xml": lambda v: self.ui.deadline_export_xml_project_file.setChecked(v),
            "delete_tmp_xml": lambda v: self.ui.deadline_delete_xml_file_after_export.setChecked(v),
            "missing_footage": lambda v: self.ui.deadline_continue_on_missing_footage.setChecked(v),
            "job_dependencies": lambda v: self.ui.deadline_dependencies.set_text(v),
            "comment": lambda v: self.ui.deadline_comment.setText(to_text(v)),
            "group_submissions": lambda v: self.ui.deadline_group_submissions.setChecked(v),
        }

        for key, value in settings.items():
            if key in self.qsettings_ignore_list:
                continue

            setter = setters.get(key)
            if setter:
                setter(value)

    ####################################
    # Deadline Submission
    ####################################
    def apply_and_submit(self):
        """
            Apply the settings, save, and submit the included rows to Deadline
        """
        if not self.question_box(
            "Save Project",
            "Saving the project is required before submitting to Deadline. Do you want to save the project now?",
        ):
            return

        logger.debug("Applying settings and submitting to Deadline")
        self.apply_to_render_queue_items()
        try:
            self.session.save()
        except base.HostError as e:
            self.alert_box("Deadline Submission", "Could not save the project:\n\n%s" % e)
            return
        logger.debug("Project saved")

        self.submit_to_deadline_threaded()
        self.save_deadline_qsettings()

    ####################################
    # Deadline Lists
    ####################################
    def get_machine_list(self):
        """
            Get the machine list from Deadline
            Returns: A list of machines
        """
        logger.debug("Getting machine list from Deadline")
        result = self.call_deadline_command(["-GetSlaveNames"])
        logger.debug("Machine list: %s" % result)

        #Parse the result, only add from the fourth line onwards
        machines = self.parse_non_empty_lines(result)
        logger.debug("Returning machine list: %s" % machines)
        return machines

    def get_pool_list(self):
        """
            Get the pool list from Deadline
            Returns: A list of pools
        """
        logger.debug("Getting pool list from Deadline")
        result = self.call_deadline_command(["-Pools"])
        logger.debug("Pool list: %s" % result)

        # Parse the result, only add from the fourth line onwards
        pools = self.parse_non_empty_lines(result)
        return pools

    def get_group_list(self):
        """
            Get the group list from Deadline
            Returns: A list of groups
        """
        logger.debug("Getting group list from Deadline")
        result = self.call_deadline_command(["-Groups"])
        logger.debug("Group list: %s" % result)

        # Parse the result, only add from the fourth line onwards
        groups = self.parse_non_empty_lines(result)
        return groups

    def get_limit_group_list(self):
        """
            Get the limit group list from Deadline
            :returns: A list of limit groups
        """
        logger.debug("Getting limit group list from Deadline")
        result = self.call_deadline_command(["-LimitGroups"])
        logger.debug("Limit group list: %s" % result)

        # Parse the result, only add from the fourth line onwards
        limit_groups = self.parse_non_empty_lines(result)
        return limit_groups

    @staticmethod
    def parse_non_empty_lines(result):
        """
        Parse non-empty lines from the given result.

        Args:
            result (str): The string to parse.

        Returns:
            list: A list of non-empty lines.
        """
        return [line.strip() for line in result.splitlines() if line.strip()]

    ####################################
    # Deadline Dialogs
    ####################################
    def _exec_item_selection_dialog(self, title, items, target_widget):
        """
            Show an ItemSelectionDialog parented to the window, then delete it.
        """
        dialog = ItemSelectionDialog(self.dialog_parent(), item_list=items, widget=target_widget)
        self.style_popup(dialog)
        dialog.setWindowTitle(title)
        dialog.setWindowModality(QtCore.Qt.WindowModal)
        try:
            dialog.exec_()
        finally:
            dialog.deleteLater()

    def show_machine_list_dialog(self):
        """
            Show the machine list dialog
        """
        logger.debug("Showing machine list dialog")
        machines = self.get_machine_list()

        if not machines:
            self.alert_box("No machines found", "No machines found in the Deadline machine list")
            return

        self._exec_item_selection_dialog("Select Machine List", machines, self.ui.deadline_machine_list)

    def show_limit_group_list_dialog(self):
        """
            Show the limit group list dialog
        """
        logger.debug("Showing limit group list dialog")
        limit_groups = self.get_limit_group_list()

        if not limit_groups:
            self.alert_box("No limit groups found", "No limit groups found in the Deadline limit group list")
            return

        self._exec_item_selection_dialog("Select Limit Groups", limit_groups, self.ui.deadline_limits)

    ########################################
    # Threaded functions
    ########################################
    def prepare_deadline_jobs(self):
        """
            Build everything needed to submit the included rows, on the GUI thread. The submission
            worker then only copies files, runs AfterFX.com and talks to Deadline over HTTP.

            Returns:
                tuple: (jobs, error_message). Rows that fail a check are marked in the table and
                described in error_message.
        """
        if not self.deadline_settings_initialized:
            self.populate_deadline_settings(wait=True)
        if self.active_row_count() == 0:
            return [], "No render queue items available"
        deadline_settings = self.get_deadline_settings()
        if deadline_settings is None:
            return [], "Could not read the Deadline settings"
        try:
            jobs, errors = self.session.prepare_deadline(self.active_rows(), deadline_settings)
        except SessionError as e:
            self.warning_box("Deadline Submission", str(e))
            return [], str(e)
        except base.HostError as e:
            return [], "Can't read the After Effects project: %s" % e

        error_message = ""
        for key, message in errors.items():
            error_message += message + "\n"
            self.on_submission_item_update(key, "Check failed", message, False)
        return jobs, error_message

    def submit_to_deadline_threaded(self):
        """
            Submit the prepared jobs on a worker thread, showing each row's progress in its
            status cell.
        """
        if self.is_busy():
            self.warning_box("Deadline Submission", "A submission is already running.")
            return

        self.toggle_buttons(False)
        try:
            jobs, self._submission_prep_errors = self.prepare_deadline_jobs()
        except Exception as e:
            logger.error(traceback.format_exc())
            jobs, self._submission_prep_errors = [], f"Failed to prepare the submission: {e}"

        if not jobs:
            self.toggle_buttons(True)
            self.message_box("Deadline Submission",
                             f"Nothing was submitted.\n\n{self._submission_prep_errors}".strip())
            return

        self.show_progress_bar(format_text="Submitting to Deadline...")
        for job in jobs:
            self.set_row_status(self.row_for_key(job["key"]), "busy", "Queued for submit", title="Waiting")

        # Thread parented to this widget and kept on self (named _submit_thread so it doesn't
        # shadow QObject.thread()). closeEvent refuses to close while it runs.
        self._submit_thread = QtCore.QThread(self)
        self._submit_worker = DeadlineSubmissionWorker(jobs, self.session, self.thread_log)
        self._submit_worker.moveToThread(self._submit_thread)

        # The worker lives in the other thread, so these are queued connections and every slot
        # below runs on the GUI thread.
        self._submit_thread.started.connect(self._submit_worker.run)
        self._submit_worker.progress.connect(self.on_submission_progress)
        self._submit_worker.item_update.connect(self.on_submission_item_update)
        self._submit_worker.job_submitted.connect(self.on_job_submitted)
        self._submitted_jobs = []
        self._submit_worker.row_progress.connect(self.on_submission_row_progress)
        self._submit_worker.finished.connect(self._submit_thread.quit)
        self._submit_worker.finished.connect(self._submit_worker.deleteLater)
        self._submit_worker.finished.connect(self.on_submission_finished)

        self._submit_thread.start()

    def on_submission_item_update(self, key, short_message, detail, success=True):
        """
            Show the submission result for a row (by row key).
        """
        row = self.row_for_key(key)
        if success:
            self.set_row_status(row, "submitted", short_message, detail or "Submitted to Deadline")
        else:
            self.set_row_status(row, "error", short_message, detail or "Submission Failed", title="Failed")

    def on_submission_row_progress(self, key, message):
        """
            Show a submission step for a row (copying, manifests, submitting).
        """
        self.set_row_status(self.row_for_key(key), "busy", message)

    def on_submission_progress(self, percent, message):
        """
            Update the overall submission progress bar and message.

            Arguments:
                percent (int): The percent to update.
                message (str): The message to display.
        """
        self.update_progress_bar(percent)
        self.update_progress_bar_format(message)

    def on_submission_finished(self, error_message, num_successful_submissions):
        """
            Handle the completion of the Deadline submission process, closing the progress dialog and showing a
            message box with the results.

            Arguments:
                error_message (str): The message to display.
                num_successful_submissions (int): The number of successful submissions.
        """
        # Let the thread finish before anything can close the window.
        if self._submit_thread is not None:
            self._submit_thread.wait()
            self._submit_thread.deleteLater()
            self._submit_thread = None
        self._submit_worker = None

        self.hide_progress_bar()
        self.toggle_buttons(True)
        self.link_submitted_jobs()

        error_message = (self._submission_prep_errors or "") + (error_message or "")
        self._submission_prep_errors = ""

        if error_message:
            self.message_box(
                "Deadline Submission",
                f"{num_successful_submissions} job(s) submitted to Deadline.\n\nProblems:\n{error_message}")
        else:
            self.message_box("Deadline Submission",
                             f"Submission completed successfully.\n\n{num_successful_submissions} jobs submitted to Deadline.")
        self.activateWindow()


class GuiThreadLogRelay(QtCore.QObject):
    """
        A logger for worker threads that hands every record to the GUI thread.

        Log handlers set up by the host application (or a log panel in the window) aren't always
        thread safe, so worker threads log through this relay, which hands every record to the
        GUI thread. Create this on the GUI thread.
    """
    record = QtCore.Signal(int, str)

    def __init__(self, target_logger, parent=None):
        super(GuiThreadLogRelay, self).__init__(parent)
        self._logger = target_logger
        self.record.connect(self._on_record, QtCore.Qt.QueuedConnection)

    @QtCore.Slot(int, str)
    def _on_record(self, level, message):
        self._logger.log(level, message)

    def log(self, level, message, *args):
        if args:
            message = message % args
        app = QtCore.QCoreApplication.instance()
        if app is not None and QtCore.QThread.currentThread() == app.thread():
            self._logger.log(level, message)
        else:
            self.record.emit(level, str(message))

    def debug(self, message, *args):
        self.log(logging.DEBUG, message, *args)

    def info(self, message, *args):
        self.log(logging.INFO, message, *args)

    def warning(self, message, *args):
        self.log(logging.WARNING, message, *args)

    def error(self, message, *args):
        self.log(logging.ERROR, message, *args)


class _CallableWorker(QtCore.QObject):
    """
        Runs one callable in a worker thread (see AppDialog.run_blocking_in_thread).
    """
    finished = QtCore.Signal()

    def __init__(self, func):
        super(_CallableWorker, self).__init__()
        self._func = func

    @QtCore.Slot()
    def run(self):
        try:
            self._func()
        finally:
            self.finished.emit()



class DeadlineSubmissionWorker(QtCore.QObject):
    """
        Worker class for handling the Deadline submission process in a separate thread, allowing for progress updates
        and UI responsiveness.

        It only gets plain data (from AppDialog.prepare_deadline_jobs) and the session's run_*
        methods, and never touches widgets or the After Effects host: neither is thread safe.

        Signals:
            progress (int, str): Emitted to update overall submission progress (percent, message).
            finished (str, int): Emitted when submission is finished (error_message, num_successful_submissions).
            item_update (int, str, str, bool): A row's result (row, short message, detail, success).
            row_progress (int, str): A row's current step (row, message).
    """
    progress = QtCore.Signal(int, str)  # percent, message
    finished = QtCore.Signal(str, int)  # error message, num_successful_submissions
    item_update = QtCore.Signal(object, str, str, bool)  # row key, short message, detail, success
    row_progress = QtCore.Signal(object, str)  # row key, message
    job_submitted = QtCore.Signal(object, str)  # row key, Deadline job ID

    def __init__(self, jobs, session, log):
        super(DeadlineSubmissionWorker, self).__init__()
        self.jobs = jobs
        self.session = session
        # Thread-safe logging (see GuiThreadLogRelay)
        self.log = log

    @QtCore.Slot()
    def run(self):
        """
            Copy the render scene, generate the manifests and submit each prepared job.
        """
        error_message = ""
        num_successful_submissions = 0
        try:
            total = max(1, len(self.jobs))
            for idx, job in enumerate(self.jobs):
                key = job["key"]
                comp_name = job["comp_name"]
                self.progress.emit(int(idx / total * 100), f"Submitting {comp_name} to Deadline...")
                try:
                    job_id = self.session.run_deadline_job(
                        job, progress=lambda message, key=key: self.row_progress.emit(key, message), log=self.log)
                except Exception as e:
                    self.log.error(traceback.format_exc())
                    self._fail(key, "Submit failed", str(e))
                    error_message += "%s\n" % e
                    continue
                num_successful_submissions += 1
                detail = f"Submitted comp '{comp_name}' to Deadline. Job ID: {job_id}"
                if job.get("publish_job_id"):
                    detail += f"\nPublish job ID: {job['publish_job_id']}"
                if job.get("publish_error"):
                    detail += f"\nThe publish job wasn't submitted: {job['publish_error']}"
                    error_message += "%s: the publish job wasn't submitted: %s\n" % (comp_name, job["publish_error"])
                self.item_update.emit(key, f"Job {str(job_id)[-8:]}", detail, True)
                self.job_submitted.emit(key, str(job_id))
            self.progress.emit(100, "Finished submitting to Deadline")
        except Exception as e:
            self.log.error(traceback.format_exc())
            error_message += str(e)
        finally:
            # Always emit, so the UI is unlocked and the thread is stopped.
            self.finished.emit(error_message, num_successful_submissions)

    def _fail(self, key, short_message, detail):
        self.item_update.emit(key, short_message, detail, False)
