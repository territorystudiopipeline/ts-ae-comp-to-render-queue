"""
The window, driven headless (Qt offscreen) on the in-memory demo project: opening, Apply, bad rows,
remove, a local render followed to the end, Deadline submission, re-queue and Clear Finished.
Message boxes are replaced by recorders. Needs QtPy and a Qt binding (skipped otherwise).
"""
import os
import time

import pytest

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
QtWidgets = pytest.importorskip("qtpy.QtWidgets")
from qtpy import QtCore  # noqa: E402

from ts_ae_comp_to_render_queue.host import base  # noqa: E402
from ts_ae_comp_to_render_queue.services import frame_ranges as fr  # noqa: E402
from ts_ae_comp_to_render_queue.services.deadline import submit as deadline_submit  # noqa: E402
from ts_ae_comp_to_render_queue.testing.demo_project import demo_session, demo_state  # noqa: E402
from ts_ae_comp_to_render_queue.ui.main_window import AppDialog  # noqa: E402


@pytest.fixture(scope="module")
def app():
    return QtWidgets.QApplication.instance() or QtWidgets.QApplication([])


def wait_until(condition, timeout=10.0):
    end = time.time() + timeout
    while time.time() < end:
        QtWidgets.QApplication.processEvents()
        if condition():
            return True
        time.sleep(0.01)
    return condition()


class FakeScripts(object):
    def __init__(self):
        self.runs = []

    def run(self, script, args=None, timeout=None, strict=True, log=None):
        self.runs.append(os.path.basename(script))
        return None, []


@pytest.fixture
def window(app, tmp_path, monkeypatch):
    state = demo_state()
    project = tmp_path / "sq010_comp_v003.aep"
    project.write_text("aep")
    state["file"] = str(project)
    session = demo_session(state)
    session._template_data = dict(session.context.template_data(), root={"work": str(tmp_path / "projects")})
    session._script_transport = FakeScripts()
    # Saved UI state (column widths, Show finished, Deadline panel) goes to a folder of its own
    for fmt in (QtCore.QSettings.NativeFormat, QtCore.QSettings.IniFormat):
        QtCore.QSettings.setPath(fmt, QtCore.QSettings.UserScope, str(tmp_path / "qsettings"))
    monkeypatch.setattr(AppDialog, "get_deadline_command", staticmethod(lambda: "/no/deadlinecommand"))
    boxes = []
    for name in ("alert_box", "warning_box", "message_box"):
        monkeypatch.setattr(AppDialog, name, lambda self, title, text, name=name: boxes.append((name, title, text)))
    monkeypatch.setattr(AppDialog, "question_box", lambda self, title, text: True)
    win = AppDialog(session)
    win.boxes = boxes
    win.show()
    yield win
    wait_until(lambda: not win.is_busy())
    win.close()
    QtWidgets.QApplication.processEvents()


def rows(win):
    table = win.ui.compTableWidget
    return [(table.item(r, 0).text(), win.row_status(r), table.isRowHidden(r)) for r in range(table.rowCount())]


def row_of(win, comp_name, editable=True):
    table = win.ui.compTableWidget
    for r in range(table.rowCount()):
        if table.item(r, 0).text() == comp_name and win.is_row_finished(r) != editable:
            return r
    raise LookupError(comp_name)


def test_opening_adds_the_selected_comps_and_lists_the_queue(window):
    assert rows(window) == [
        ("sq010_sh010_comp", "ready", False),
        ("sq010_titles", "needs_output", False),
        ("sq010_sh030_comp", "done", True),           # finished: hidden until Show finished
        ("sq010_sh020_comp", "submitted", False),     # farm row from the Deadline tag
        ("sq010_sh020_comp", "needs_output", False),  # selected in the Project panel, added on open
    ]
    assert window.ui.compTableWidget.cellWidget(0, 2).text() == "1025 - 1074"
    window.ui.showFinishedCheckBox.setChecked(True)
    assert not window.ui.compTableWidget.isRowHidden(2)
    assert "Show finished (1)" == window.ui.showFinishedCheckBox.text()


def test_apply(window):
    table = window.ui.compTableWidget
    titles = row_of(window, "sq010_titles")
    table.cellWidget(titles, 4).setCurrentText("prores 422")
    table.cellWidget(titles, 3).setCurrentText(fr.LABELS[fr.COMP])
    assert table.cellWidget(titles, 2).text() == "0 - 49"   # 2s at 25fps, starting at frame 0

    assert window.apply_to_render_queue_items() is True
    assert window.row_status(titles) == "ready"
    item = window.session.item(window.row_locator(titles))
    assert item["status"] == base.QUEUED
    assert item["outputModules"][0]["name"] == "prores 422"
    assert item["outputModules"][0]["path"].endswith(os.path.join("sq010_titles", "mov", "sq010_titles.mov"))
    assert os.path.isdir(os.path.dirname(item["outputModules"][0]["path"]))


def test_bad_rows_show_why_and_are_left_out(window):
    table = window.ui.compTableWidget
    shot = row_of(window, "sq010_sh010_comp")
    table.cellWidget(shot, 3).setCurrentText(fr.LABELS[fr.CUSTOM])
    table.cellWidget(shot, 2).setText("2000 - 2100")
    window.apply_to_render_queue_items()
    assert window.row_status(shot) == "error"
    assert table.item(shot, window.COL_INCLUDE).checkState() == QtCore.Qt.Unchecked


def test_remove(window):
    window._remove_rows([row_of(window, "sq010_titles")])
    assert "sq010_titles" not in [name for name, _, _ in rows(window)]
    assert all(i["compId"] != 103 for i in window.session.snapshot["items"])


def test_local_render_is_followed_to_the_end(window):
    table = window.ui.compTableWidget
    for comp in ("sq010_titles", "sq010_sh020_comp"):
        table.item(row_of(window, comp), window.COL_INCLUDE).setCheckState(QtCore.Qt.Unchecked)
    window.render_current_queue_items()
    monitor = window._render_monitor
    assert monitor is not None
    host = window.session.host
    assert host.state["rendering"] is True
    assert window.session._script_transport.runs == ["generate_manifest_for_all_comps.jsx"]
    scene = window.session.path_for(window.session.item({"index": 1, "compId": 101}),
                                    window.presets["EXR"], True)
    assert os.path.isfile(scene)   # the render scene copy

    shot = row_of(window, "sq010_sh010_comp")
    host.state["queue"][0]["status"] = base.RENDERING
    monitor._poll()
    assert window.row_status(shot) == "busy"
    host.state["queue"][0]["status"] = base.DONE
    host.state["rendering"] = False
    monitor._poll()
    monitor._poll()
    assert wait_until(lambda: window._render_monitor is None)
    assert window.row_status(row_of(window, "sq010_sh010_comp", editable=False)) == "done"
    assert "Render finished" in window.ui.hintLabel.text()


def test_deadline_submission_links_the_job(window, monkeypatch):
    submitted = []
    monkeypatch.setattr(deadline_submit, "submit_job",
                        lambda connection, job, plugin, log=None: submitted.append(job["Name"]) or "65aa00bb11cc22dd33ee44ff")
    table = window.ui.compTableWidget
    for comp in ("sq010_titles", "sq010_sh020_comp"):
        table.item(row_of(window, comp), window.COL_INCLUDE).setCheckState(QtCore.Qt.Unchecked)
    window.apply_and_submit()
    assert wait_until(lambda: window._submit_thread is None)
    assert submitted == ["ABC - sq010_comp_v003.aep - sq010_sh010_comp - EXR"]
    farm = row_of(window, "sq010_sh010_comp", editable=False)
    assert window.row_job_id(farm) == "65aa00bb11cc22dd33ee44ff"
    item = window.session.item(window.row_locator(farm))
    assert (item["status"], item["comment"]) == (base.UNQUEUED, "[Deadline 65aa00bb11cc22dd33ee44ff queued]")
    assert window.boxes[-1][1] == "Deadline Submission"


def test_requeue_and_clear_finished(window):
    window.ui.showFinishedCheckBox.setChecked(True)
    done = row_of(window, "sq010_sh030_comp", editable=False)
    window.ui.contextMenuRow = done
    window.requeue_finished_rows()
    assert ("sq010_sh030_comp", "ready", False) in rows(window)        # the queued copy
    window.clear_render_queue_items()
    assert [name for name, status, _ in rows(window) if status == "done"] == []
    assert window.boxes[-1][1] == "Clear Render Queue Items"


# ---------------------------------------------------------------- publishing (AYON, fake publisher)

def publish_cells(win, row):
    table = win.ui.compTableWidget
    return (table.item(row, win.COL_PUBLISH).checkState() == QtCore.Qt.Checked,
            table.cellWidget(row, win.COL_PRODUCT).currentData(),
            table.cellWidget(row, win.COL_VARIANT).text(),
            table.cellWidget(row, win.COL_CONTEXT).text(),
            table.cellWidget(row, win.COL_TASK).currentText())


def test_publish_columns_show_where_each_comp_publishes(window):
    shot = row_of(window, "sq010_sh010_comp")
    titles = row_of(window, "sq010_titles")
    assert publish_cells(window, shot) == (False, "graphics", "Main", "sq010_sh010", "comp")
    assert publish_cells(window, titles)[3:] == ("sq010", "comp")          # the sequence
    tasks = window.ui.compTableWidget.cellWidget(shot, window.COL_TASK)
    assert [tasks.itemText(i) for i in range(tasks.count())] == ["comp", "comp_wip", "gfx"]
    assert not window.ui.compTableWidget.isColumnHidden(window.COL_PUBLISH)


def test_apply_sets_up_publishing(window):
    table = window.ui.compTableWidget
    shot = row_of(window, "sq010_sh010_comp")
    table.item(shot, window.COL_PUBLISH).setCheckState(QtCore.Qt.Checked)
    window.apply_to_render_queue_items()
    instance = window.session.publisher.instances[101]
    assert (instance["productName"], instance["folderPath"], instance["task"], instance["active"]) == (
        "GFX_sq010_sh010_comp_", "/shots/sq010/sq010_sh010", "comp", True)
    assert window.row_status(shot) == "ready"
    status_tip = window.ui.compTableWidget.cellWidget(shot, 1).toolTip()
    assert "Publishes as GFX_sq010_sh010_comp_ to /shots/sq010/sq010_sh010 / comp" in status_tip
    # unticked rows get an instance too, inactive
    assert window.session.publisher.instances[103]["active"] is False


def test_picked_context_and_task(window):
    table = window.ui.compTableWidget
    shot = row_of(window, "sq010_sh010_comp")
    window.set_row_context(shot, "/assets/characters/heroA", "model")
    assert publish_cells(window, shot)[3:] == ("heroA", "model")
    table.cellWidget(shot, window.COL_TASK).setCurrentText("comp")
    titles = row_of(window, "sq010_titles")
    table.cellWidget(titles, window.COL_TASK).setCurrentText("comp")   # unchanged: nothing picked
    window.apply_to_render_queue_items()
    instances = window.session.publisher.instances
    assert (instances[101]["folderPath"], instances[101]["task"], instances[101]["contextSource"]) == (
        "/assets/characters/heroA", "comp", "picked")
    assert instances[103]["contextSource"] == "naming"


def test_two_slapcomps_on_one_shot_are_flagged(window):
    table = window.ui.compTableWidget
    window.session.host.state["items"][1]["name"] = "sq010_sh010_slap_b"   # comp 102 also names the shot
    window.create_table_entries()
    rows = [row_of(window, "sq010_sh010_comp"), row_of(window, "sq010_sh010_slap_b")]
    for row in rows:
        table.item(row, window.COL_PUBLISH).setCheckState(QtCore.Qt.Checked)
        table.cellWidget(row, window.COL_PRODUCT).setCurrentIndex(
            table.cellWidget(row, window.COL_PRODUCT).findData("slapcomp"))
    window.apply_to_render_queue_items()
    assert [window.row_status(r) for r in rows] == ["warning", "warning"]
    assert "SLAP_sq010_sh010_slap" in window.ui.compTableWidget.cellWidget(rows[0], 1).toolTip()


def test_removing_a_row_removes_its_instance(window):
    window.apply_to_render_queue_items()
    assert 103 in window.session.publisher.instances
    window._remove_rows([row_of(window, "sq010_titles")])
    assert 103 not in window.session.publisher.instances


def test_without_ayon_the_publish_columns_are_hidden(app, tmp_path, monkeypatch):
    session = demo_session()
    session.publisher = None
    monkeypatch.setattr(AppDialog, "get_deadline_command", staticmethod(lambda: "/no/deadlinecommand"))
    for fmt in (QtCore.QSettings.NativeFormat, QtCore.QSettings.IniFormat):
        QtCore.QSettings.setPath(fmt, QtCore.QSettings.UserScope, str(tmp_path / "qsettings"))
    win = AppDialog(session)
    try:
        assert all(win.ui.compTableWidget.isColumnHidden(c) for c in win.PUBLISH_COLUMNS)
        assert "publish" not in win.row_settings(0)
    finally:
        wait_until(lambda: not win.is_busy())
        win.close()


def test_context_picker(app):
    from ts_ae_comp_to_render_queue.ui.context_picker import ContextPicker
    picker = ContextPicker(demo_session(), "/shots/sq010/sq010_sh010", "comp_wip")
    assert picker.selected() == ("/shots/sq010/sq010_sh010", "comp_wip")
    picker.search.setText("hero")
    picker.refresh_folders()
    assert [picker.folders.item(i).text() for i in range(picker.folders.count())] == [
        "/assets/characters/heroA", "/assets/master/heroA_master"]
    picker.folders.setCurrentRow(1)
    assert picker.selected() == ("/assets/master/heroA_master", "comp")
    assert picker.ok_button.isEnabled()
    picker.deleteLater()


def test_deadline_submission_with_publish_sends_a_publish_job(window, monkeypatch):
    submitted = []
    monkeypatch.setattr(deadline_submit, "submit_job",
                        lambda connection, job, plugin, log=None: submitted.append(job["Name"]) or "job%d" % len(submitted))
    table = window.ui.compTableWidget
    for comp in ("sq010_titles", "sq010_sh020_comp"):
        table.item(row_of(window, comp), window.COL_INCLUDE).setCheckState(QtCore.Qt.Unchecked)
    shot = row_of(window, "sq010_sh010_comp")
    table.item(shot, window.COL_PUBLISH).setCheckState(QtCore.Qt.Checked)
    table.cellWidget(shot, window.COL_TASK).setCurrentText("comp")
    window.apply_and_submit()
    assert wait_until(lambda: window._submit_thread is None)
    assert len(submitted) == 2, (submitted, window.ui.hintLabel.text())


def click_box(table, row, column):
    """Toggle a check box the way a click does: through the column's delegate."""
    delegate = table.itemDelegateForColumn(column)
    return delegate.toggle(table.model(), table.model().index(row, column))


def test_clicking_a_box_is_read_back(window):
    table = window.ui.compTableWidget
    shot = row_of(window, "sq010_sh010_comp")
    table.item(shot, window.COL_PUBLISH).setCheckState(QtCore.Qt.Unchecked)
    assert click_box(table, shot, window.COL_PUBLISH)
    assert window.row_publish_settings(shot)["publish"] is True
    assert click_box(table, shot, window.COL_INCLUDE)
    assert window.row_settings(shot)["include"] is False


def test_submit_after_clicking_publish_sends_a_publish_job(window, monkeypatch):
    submitted = []
    monkeypatch.setattr(deadline_submit, "submit_job",
                        lambda connection, job, plugin, log=None: submitted.append(job["Name"]) or "job%d" % len(submitted))
    table = window.ui.compTableWidget
    for comp in ("sq010_titles", "sq010_sh020_comp"):
        click_box(table, row_of(window, comp), window.COL_INCLUDE)
    shot = row_of(window, "sq010_sh010_comp")
    table.item(shot, window.COL_PUBLISH).setCheckState(QtCore.Qt.Unchecked)
    table.cellWidget(shot, window.COL_TASK).setCurrentText("comp")
    click_box(table, shot, window.COL_PUBLISH)
    window.apply_and_submit()
    assert wait_until(lambda: window._submit_thread is None)
    assert len(submitted) == 2, (submitted, window.ui.hintLabel.text())
