"""
Layering and packaging rules (docs/AYON_REZ_PLAN.md):

- only integrations/ayon imports AYON;
- the core (settings, output paths, host, services) never imports Qt or Toolkit at module level;
- what the rez package installs (CMakeLists.txt, package.py) covers what the code needs.

LEGACY_TOOLKIT lists the modules that still use Toolkit (sgtk) until the window is ported (plan
phase 3). The list may only shrink: a module that no longer imports Toolkit fails the test until
it's taken off the list.
"""
import ast
import importlib
import os
import re

import pytest

REPO = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
PACKAGE = "ts_ae_comp_to_render_queue"
SRC = os.path.join(REPO, "src", PACKAGE)

LEGACY_TOOLKIT = {
    "ui/main_window.py",
    "ui/layout.py",
    "ui/resources_rc.py",
    "ui/theme.py",
    "services/local_render.py",
    "services/deadline/monitor.py",
}
TOOLKIT = ("sgtk", "tank")
QT = ("qtpy", "PySide2", "PySide6", "PyQt5", "PyQt6")
AYON = ("ayon_core", "ayon_api", "ayon_aftereffects", "pyblish")


def modules():
    for base, _, files in os.walk(SRC):
        for name in sorted(files):
            if name.endswith(".py"):
                path = os.path.join(base, name)
                yield os.path.relpath(path, SRC).replace(os.sep, "/"), path


def imported(path, top_level_only=False):
    """Absolute module names a file imports."""
    tree = ast.parse(open(path, encoding="utf-8").read())
    nodes = tree.body if top_level_only else ast.walk(tree)
    for node in nodes:
        if isinstance(node, ast.Import):
            for alias in node.names:
                yield alias.name
        elif isinstance(node, ast.ImportFrom) and node.level == 0 and node.module:
            yield node.module


def starts_with(module, roots):
    return module.split(".")[0] in roots


def test_only_the_ayon_integration_imports_ayon():
    bad = [(rel, module) for rel, path in modules() if not rel.startswith("integrations/ayon/")
           for module in imported(path) if starts_with(module, AYON)]
    assert not bad


def test_core_does_not_import_qt_or_toolkit():
    bad = []
    for rel, path in modules():
        if rel.startswith(("ui/", "integrations/")) or rel in LEGACY_TOOLKIT:
            continue
        bad += [(rel, module) for module in imported(path, top_level_only=True)
                if starts_with(module, QT + TOOLKIT)]
    assert not bad


def test_only_listed_legacy_modules_use_toolkit():
    users = {rel for rel, path in modules()
             if any(starts_with(module, TOOLKIT) for module in imported(path))}
    assert users - LEGACY_TOOLKIT == set(), "new Toolkit use"
    assert LEGACY_TOOLKIT - users == set(), "ported: take these off LEGACY_TOOLKIT"


@pytest.mark.parametrize("rel", sorted(rel for rel, _ in modules()
                                       if rel not in LEGACY_TOOLKIT
                                       and not rel.startswith("integrations/ayon/")
                                       and rel != "__main__.py"))
def test_module_imports_without_ayon_or_toolkit(rel):
    name = PACKAGE + "." + rel[:-3].replace("/", ".")
    importlib.import_module(name[:-len(".__init__")] if name.endswith(".__init__") else name)


def test_every_folder_is_a_package():
    missing = [os.path.relpath(base, SRC) for base, _, files in os.walk(SRC)
               if any(f.endswith(".py") for f in files) and "__init__.py" not in files]
    assert not missing


def test_cmake_installs_every_data_file_type():
    cmake = open(os.path.join(REPO, "CMakeLists.txt"), encoding="utf-8").read()
    installed = set(re.findall(r'"src/\*\.(\w+)"', cmake))
    present = {os.path.splitext(name)[1][1:] for _, _, files in os.walk(SRC) for name in files
               if not name.endswith((".py", ".pyc"))}
    assert present <= installed, present - installed
    for pattern in ('"presets/*.aep"', '"ayon_plugins/*.py"'):
        assert pattern in cmake


def test_package_py_matches_the_layout():
    text = open(os.path.join(REPO, "package.py"), encoding="utf-8").read()
    assert re.search(r'^name = "%s"$' % PACKAGE, text, re.M)
    for path in re.findall(r'"\{root\}/([^"]+)"', text):
        assert os.path.isdir(os.path.join(REPO, path)), path
