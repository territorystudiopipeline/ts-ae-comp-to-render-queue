"""
Make QtPy use the Qt binding the host application already loaded.

Two Qt bindings in one process crash the application. Inside AYON the window lives in AYON's After
Effects host process, which has loaded its own binding (PySide6 or PySide2) already; a rez package
that also brings a different binding would otherwise be picked by QtPy. Call ``ensure_binding()``
before anything imports qtpy (integrations/ayon/launch.py does). Taken from scene_fx_manager.
"""
import logging
import os
import sys

logger = logging.getLogger(__name__)
ORDER = ("PySide6", "PySide2", "PyQt6", "PyQt5")


class QtBindingError(RuntimeError):
    pass


def loaded_binding():
    for name in ORDER:
        if name in sys.modules:
            return name
    return None


def ensure_binding():
    loaded = loaded_binding()
    if loaded is None:
        return
    if "qtpy" in sys.modules:
        import qtpy
        if qtpy.API_NAME != loaded:
            raise QtBindingError("QtPy already uses %s but the application loaded %s"
                                 % (qtpy.API_NAME, loaded))
        return
    os.environ["QT_API"] = loaded.lower()
    logger.debug("QtPy pinned to %s", loaded)
