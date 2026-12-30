# -*- coding: utf-8 -*-

name = "ts_ae_comp_to_render_queue"

version = "<version>"

description = \
    """ After Effects render queue tool: sets up render queue items with the studio output
    templates, renders locally or on Deadline, and publishes the results with headless CookBook
    (a cookbook-publish job on Deadline after each render).
    NOTE: the <version> token is automatically replaced by the release tool.
    """

# Both are optional at run time, so they are weak requirements: they only constrain a resolve
# that already has them. Inside AYON, qtpy comes from AYON's own Python, and a second copy from
# rez would come first on PYTHONPATH (see docs/AYON_REZ_PLAN.md, risk R3).
requires = [
    "~QtPy",
    "~ts_qt_utils",      # the studio look (StyleLoader, InfoTag) and the log panel when available
    "~ts_logger",        # the log panel and log file
    # cookbook-publish runs on the farm with this session's environment, so the After Effects
    # resolve needs CookBook; the window also names products with it, and the Deadline Web
    # Service login comes from it. Weak, so the tool still renders locally without it.
    "~cookbook",
]

# Build only: RezBuild's rez_install_python byte-compiles the .py files and needs a python
# package in the build resolve. It is not a runtime requirement.
private_build_requires = [
    "python-3.9+",
]


def commands():
    env.PYTHONPATH.append("{root}/src")
    env.TS_AE_COMP_TO_RENDER_QUEUE_ROOT = "{root}"
    # The panel button in the ayon-aftereffects fork: "Label=package.module.function" (no ":",
    # which is the path separator on Linux and macOS)
    env.TS_AYON_AE_TOOLS.append("Render Queue...=ts_ae_comp_to_render_queue.integrations.ayon.launch.show")
