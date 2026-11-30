"""
Pick the folder and task an item publishes to.

Search the project's folders by name (shots, sequences, assets, master assets...), pick one, then
one of its tasks. The lookups go through the session (AYON inside AYON, the stand-in in the demo).
"""
from qtpy import QtCore, QtWidgets


class ContextPicker(QtWidgets.QDialog):
    def __init__(self, session, folder_path=None, task=None, parent=None, title="Publish to"):
        super(ContextPicker, self).__init__(parent)
        self.session = session
        self.setWindowTitle(title)
        self.resize(560, 460)

        self.search = QtWidgets.QLineEdit(self)
        self.search.setPlaceholderText("Search folders: sq010_sh010, heroA...")
        self.search.setClearButtonEnabled(True)
        self.folders = QtWidgets.QListWidget(self)
        self.tasks = QtWidgets.QComboBox(self)
        self.info = QtWidgets.QLabel(self)
        self.info.setWordWrap(True)
        buttons = QtWidgets.QDialogButtonBox(
            QtWidgets.QDialogButtonBox.Ok | QtWidgets.QDialogButtonBox.Cancel, parent=self)
        self.ok_button = buttons.button(QtWidgets.QDialogButtonBox.Ok)

        form = QtWidgets.QFormLayout()
        form.addRow("Task", self.tasks)
        layout = QtWidgets.QVBoxLayout(self)
        layout.addWidget(self.search)
        layout.addWidget(self.folders, 1)
        layout.addLayout(form)
        layout.addWidget(self.info)
        layout.addWidget(buttons)

        self._search_timer = QtCore.QTimer(self)
        self._search_timer.setSingleShot(True)
        self._search_timer.setInterval(250)
        self._search_timer.timeout.connect(self.refresh_folders)
        self.search.textChanged.connect(lambda *_: self._search_timer.start())
        self.folders.currentItemChanged.connect(self._on_folder_changed)
        self.tasks.currentIndexChanged.connect(self._update_ok)
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)

        self._wanted_task = task
        name = folder_path.rsplit("/", 1)[-1] if folder_path else ""
        self.search.setText(name)
        self.refresh_folders(select=folder_path)

    def refresh_folders(self, select=None):
        current = select or self.folder_path()
        self.folders.clear()
        try:
            paths = self.session.search_folders(self.search.text())
        except Exception as error:  # AYON unreachable
            self.info.setText("Can't list folders: %s" % error)
            paths = []
        for path in paths:
            item = QtWidgets.QListWidgetItem(path)
            item.setData(QtCore.Qt.UserRole, path)
            self.folders.addItem(item)
            if path == current:
                self.folders.setCurrentItem(item)
        if self.folders.currentItem() is None and self.folders.count() == 1:
            self.folders.setCurrentRow(0)
        self._update_ok()

    def _on_folder_changed(self, *_):
        self.tasks.clear()
        path = self.folder_path()
        if not path:
            self._update_ok()
            return
        tasks = self.session.folder_tasks(path)
        self.tasks.addItems(tasks)
        wanted = self._wanted_task
        if wanted in tasks:
            self.tasks.setCurrentText(wanted)
        self.info.setText("" if tasks else "%s has no tasks" % path)
        self._update_ok()

    def _update_ok(self, *_):
        self.ok_button.setEnabled(bool(self.folder_path() and self.task()))

    def folder_path(self):
        item = self.folders.currentItem()
        return item.data(QtCore.Qt.UserRole) if item is not None else None

    def task(self):
        return self.tasks.currentText() or None

    def selected(self):
        """(folder path, task) after the dialog was accepted."""
        return self.folder_path(), self.task()
