"""
Opening the window: one window per process, raised again (and refreshed) if it's already open.
"""
import logging

from .qtbinding import ensure_binding

logger = logging.getLogger(__name__)

TITLE = "Render Queue"
_WINDOW = None


def open_window(session, parent=None, fallback_stylesheet=None):
    """
    Show the render queue window for ``session`` and return it.

    :param fallback_stylesheet: a callable returning a stylesheet to use when ts_qt_utils isn't
        available (inside AYON: AYON's own dark style, so the window's white icons stay visible).
    """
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
        if not window._qss and fallback_stylesheet is not None:
            try:
                window._qss = fallback_stylesheet() or ""
                window.setStyleSheet(window._qss)
            except Exception as error:
                logger.debug("No fallback stylesheet: %s", error)
        _WINDOW = window
    window.show()
    window.raise_()
    window.activateWindow()
    return window
