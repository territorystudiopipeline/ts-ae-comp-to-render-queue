# -*- coding: utf-8 -*-

name = "ts_ae_comp_to_render_queue"

version = "<version>"

description = \
    """ After Effects render queue tool: sets up render queue items with the studio output
    templates, renders locally or on Deadline, and publishes the results through AYON.
    NOTE: the <version> token is automatically replaced by the release tool.
    """

# Both are optional at run time, so they are weak requirements: they only constrain a resolve
# that already has them. Inside AYON, qtpy comes from AYON's own Python, and a second copy from
# rez would come first on PYTHONPATH (see docs/AYON_REZ_PLAN.md, risk R3).
requires = [
    "~QtPy",
    "~ts_qt_utils",      # the studio look (StyleLoader, InfoTag) when available
]

# Build only: RezBuild's rez_install_python byte-compiles the .py files and needs a python
# package in the build resolve. It is not a runtime requirement.
private_build_requires = [
    "python-3.9+",
]


def commands():
    env.PYTHONPATH.append("{root}/src")
    env.TS_AE_COMP_TO_RENDER_QUEUE_ROOT = "{root}"
    # AYON publish plug-ins (frame range from the render queue item). pyblish reads this
    # variable, and AYON discovers publish plug-ins through pyblish.
    env.PYBLISHPLUGINPATH.append("{root}/ayon_plugins/publish")
