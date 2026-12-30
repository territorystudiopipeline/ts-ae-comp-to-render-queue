"""The tool's log, through the studio's ts_logger, so the window can show it in a log panel.

ts_logger's LoggerManager registers the folder of the module that creates it as the app, so this
module sits at the package root: every module of the tool then logs to the app's handlers. The
window's LoggerWidget (ts_qt_utils) finds the manager and adds its own handler.

ts_logger is optional: without it the tool logs as before, through the host's handlers.
"""
import logging

logger = logging.getLogger(__name__)

APP_NAME = "ts_ae_comp_to_render_queue"

_MANAGER = None  # None: not tried yet; False: ts_logger isn't available


def initialize():
    """Set up the tool's ts_logger manager, once per process.

    Returns:
        ts_logger.LoggerManager: The manager, or None if ts_logger isn't available.
    """
    global _MANAGER
    if _MANAGER is None:
        _MANAGER = _create_manager() or False
    return _MANAGER or None


def log_file():
    """The log file this session writes to.

    Returns:
        str: The file path, or None without ts_logger or a log file.
    """
    manager = initialize()
    handler = manager.get_handler("file") if manager else None
    return getattr(handler, "baseFilename", None)


def _create_manager():
    """Create the manager, with a log file under the studio's logging folder when it's writable.

    Returns:
        ts_logger.LoggerManager: The manager, or None if ts_logger can't be used.
    """
    try:
        import ts_logger
    except ImportError as error:
        logger.info("ts_logger isn't available, so there's no log panel: %s", error)
        return None

    # ts_logger sets the root logger to DEBUG. The tool runs inside the host application, whose
    # logging that would change, so put the root level back afterwards.
    root = logging.getLogger()
    root_level = root.level
    try:
        try:
            manager = ts_logger.initialize_logger_manager(APP_NAME, print_handler=False)
        except Exception as error:
            # e.g. the logging folder on the project share can't be written. NOTE: the manager
            # that failed still unregisters this app's name from ts_logger's registry when it's
            # garbage collected (LoggerManager.__del__), so get_logger_manager() can't find the
            # one made below: the window connects its log panel to it directly.
            logger.warning("No log file (%s); logging to the window only.", error)
            # A dir_path, even empty, stops ts_logger working out the logging folder again.
            manager = ts_logger.initialize_logger_manager(APP_NAME, dir_path="", print_handler=False,
                                                          file_handler=False)
    except Exception as error:
        logger.warning("ts_logger couldn't be set up, so there's no log panel: %s", error)
        return None
    finally:
        root.setLevel(root_level)

    # Records reach ts_logger's handlers (on the root logger) whatever the root level is, as long
    # as the tool's own loggers let INFO through.
    package_logger = logging.getLogger(__package__)
    if package_logger.getEffectiveLevel() > logging.INFO:
        package_logger.setLevel(logging.INFO)
    return manager
