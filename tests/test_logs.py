"""The tool's ts_logger set-up (logs.py), with a stand-in for ts_logger."""
import logging
import sys
import types

import pytest

from ts_ae_comp_to_render_queue import logs


class FakeManager(object):
    def __init__(self, handlers):
        self.handlers = handlers

    def get_handler(self, name):
        return self.handlers.get(name)


@pytest.fixture
def fake_ts_logger(monkeypatch):
    """A ts_logger whose initialize_logger_manager records its calls and, like the real one, sets
    the root logger to DEBUG. Set ``module.fail_file`` to make the log file fail."""
    module = types.ModuleType("ts_logger")
    module.calls = []
    module.fail_file = False

    def initialize_logger_manager(name, dir_path=None, print_handler=True, file_handler=True):
        module.calls.append({"name": name, "dir_path": dir_path, "print_handler": print_handler,
                             "file_handler": file_handler})
        logging.getLogger().setLevel(logging.DEBUG)
        if file_handler and module.fail_file:
            raise OSError("Read-only file system")
        handlers = {"file": types.SimpleNamespace(baseFilename="X:/logs/rq.log")} if file_handler else {}
        return FakeManager(handlers)

    module.initialize_logger_manager = initialize_logger_manager
    monkeypatch.setitem(sys.modules, "ts_logger", module)
    monkeypatch.setattr(logs, "_MANAGER", None)
    root = logging.getLogger()
    level = root.level
    root.setLevel(logging.WARNING)
    yield module
    root.setLevel(level)
    logging.getLogger("ts_ae_comp_to_render_queue").setLevel(logging.NOTSET)


def test_no_log_file_by_default(fake_ts_logger):
    manager = logs.initialize()
    assert logs.initialize() is manager
    assert fake_ts_logger.calls == [{"name": "ts_ae_comp_to_render_queue", "dir_path": "",
                                     "print_handler": False, "file_handler": False}]
    assert logs.log_file() is None


def test_log_file_when_asked_for(fake_ts_logger):
    logs.initialize(to_file=True)
    assert fake_ts_logger.calls == [{"name": "ts_ae_comp_to_render_queue", "dir_path": None,
                                     "print_handler": False, "file_handler": True}]
    assert logs.log_file() == "X:/logs/rq.log"


def test_leaves_the_host_root_level_alone(fake_ts_logger):
    logs.initialize()
    assert logging.getLogger().level == logging.WARNING
    assert logging.getLogger("ts_ae_comp_to_render_queue").getEffectiveLevel() == logging.INFO


def test_without_a_writable_log_folder_it_logs_to_the_window_only(fake_ts_logger):
    fake_ts_logger.fail_file = True
    assert logs.initialize(to_file=True) is not None
    assert fake_ts_logger.calls[-1] == {"name": "ts_ae_comp_to_render_queue", "dir_path": "",
                                        "print_handler": False, "file_handler": False}
    assert logs.log_file() is None


def test_without_ts_logger_there_is_no_manager(monkeypatch):
    monkeypatch.setitem(sys.modules, "ts_logger", None)
    monkeypatch.setattr(logs, "_MANAGER", None)
    assert logs.initialize() is None
    assert logs.log_file() is None
