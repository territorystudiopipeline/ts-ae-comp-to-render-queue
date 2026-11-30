"""
Opening the window: one window per process, raised again (and refreshed) if it's already open.
"""
import logging

from .qtbinding import ensure_binding

logger = logging.getLogger(__name__)

TITLE = "Render Queue"
_WINDOW = None


def open_window(session, parent=None):
    """Show the render queue window for ``session`` and return it."""
    global _WINDOW
    ensure_binding()
    from qtpy import QtCore

    from .. import __version__
    from .main_window import AppDialog

    window = _WINDOW
    try:
        alive = window is not None and window.isVisible()
    except RuntimeError:  # the C++ object was deleted
        alive = False
    if alive and window.session is session:
        window.create_table_entries()
    else:
        window = AppDialog(session, parent=parent)
        window.setWindowTitle("%s %s" % (TITLE, __version__))
        window.setWindowFlags(window.windowFlags() | QtCore.Qt.Window)
        window.setAttribute(QtCore.Qt.WA_DeleteOnClose, True)
        _WINDOW = window
    window.show()
    window.raise_()
    window.activateWindow()
    return window
