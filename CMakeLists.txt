cmake_minimum_required(VERSION 4.2)

project("ts_ae_comp_to_render_queue"
    LANGUAGES
        NONE
)

include(RezBuild)

file(GLOB_RECURSE py_files "src/*.py")
rez_install_python(
    py
    FILES ${py_files}
    DESTINATION .
)

#   *.jsx   the After Effects scripts (manifests)
#   *.json  the default settings
#   *.qss   the window's style overrides
#   *.png   the window's icons
file(GLOB_RECURSE data_files "src/*.jsx" "src/*.json" "src/*.qss" "src/*.png")
rez_install_files(
    ${data_files}
    DESTINATION .
)

# Output module presets, imported into After Effects when a template is missing
file(GLOB preset_files "presets/*.aep")
rez_install_files(
    ${preset_files}
    DESTINATION .
)

# AYON plug-ins are loaded from source by pyblish / AYON, so they're installed as plain files
file(GLOB_RECURSE ayon_plugin_files "ayon_plugins/*.py")
rez_install_files(
    ${ayon_plugin_files}
    DESTINATION .
)
