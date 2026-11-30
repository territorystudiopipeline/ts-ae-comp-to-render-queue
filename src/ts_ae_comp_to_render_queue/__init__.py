"""ts_ae_comp_to_render_queue: set up After Effects render queue items with the studio output
templates, render them locally or on Deadline, and publish the results through AYON.

Layers (each only talks to the ones below it; tests/test_architecture.py checks this):

    ui/                 the window (Qt, through qtpy)
    integrations/ayon/  everything that imports ayon_core / ayon_api / ayon_aftereffects
    services/           local renders, Deadline submission and monitoring, publish planning
    host/               After Effects: ExtendScript and the ways of running it
    settings.py, output_paths.py   plain Python, no Qt, no AYON

See docs/AYON_REZ_PLAN.md for where this is heading.
"""
__version__ = "2.0.0.dev0"
