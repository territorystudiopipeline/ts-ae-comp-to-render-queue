"""
Command line, for checking the After Effects layer on a real machine without the window.

    python -m ts_ae_comp_to_render_queue ping      --ae-version 26.0
    python -m ts_ae_comp_to_render_queue snapshot  --ae-version 26.0 [--json]
    python -m ts_ae_comp_to_render_queue selftest  --ae-version 26.0
    python -m ts_ae_comp_to_render_queue demo      (the window on a demo project, no After Effects)

Talks to the open After Effects through AfterFX.com (Windows), found from --ae-version or given
with --afterfx. ``ping`` and ``snapshot`` only read. ``selftest`` checks the After Effects behaviour
the package relies on, on a temporary comp it removes again; run it in an empty project to be safe.
"""
import argparse
import json
import logging
import sys
import tempfile

from . import __version__
from .host import base
from .host.aftereffects.host import AEHost
from .host.aftereffects.transports import AfterFXComTransport
from .settings import load_settings


def _host(args):
    transport = AfterFXComTransport(ae_version=args.ae_version, afterfx_path=args.afterfx,
                                    timeout=args.timeout)
    return AEHost(transport)


def _print_snapshot(snap, out):
    project = snap["project"]
    out.write("Project:   %s\n" % (project["path"] or "(not saved)"))
    out.write("AE:        %s   rendering: %s\n" % (project["hostVersion"], snap["rendering"]))
    out.write("Templates: %s\n" % ", ".join(snap["templates"]))
    out.write("Queue:\n")
    for item in snap["items"]:
        comp = item["comp"]
        start = comp["displayStartFrame"] + int(round(item["timeSpanStart"] / comp["frameDuration"]))
        count = int(round(item["timeSpanDuration"] / comp["frameDuration"]))
        out.write("  %2d  %-30s %-13s frames %d-%d  %s\n" % (
            item["index"], comp["name"], item["status"], start, start + count - 1,
            "; ".join("%s -> %s" % (m["name"], m["path"]) for m in item["outputModules"])))


def run_demo():
    """The window on the in-memory demo project (needs QtPy and a Qt binding)."""
    from qtpy import QtWidgets

    from .testing.demo_project import demo_session
    from .ui.window import open_window

    app = QtWidgets.QApplication.instance() or QtWidgets.QApplication(sys.argv[:1])
    open_window(demo_session())
    return app.exec_()


def main(argv=None, out=None):
    out = out or sys.stdout
    parser = argparse.ArgumentParser(prog="ts_ae_comp_to_render_queue",
                                     description="Render queue tool %s: After Effects checks." % __version__)
    parser.add_argument("command", choices=("ping", "snapshot", "selftest", "demo"))
    parser.add_argument("--ae-version", help="After Effects version, e.g. 26.0 (finds AfterFX.com)")
    parser.add_argument("--afterfx", help="AfterFX.com to use instead of finding it")
    parser.add_argument("--timeout", type=float, default=120, help="seconds to wait for After Effects")
    parser.add_argument("--json", action="store_true", help="print JSON")
    parser.add_argument("--output-folder", help="selftest: folder for a test output path (default: temp)")
    parser.add_argument("--preset", help="selftest: preset .aep to test importing (default: the first preset)")
    parser.add_argument("-v", "--verbose", action="store_true")
    args = parser.parse_args(argv)
    logging.basicConfig(level=logging.DEBUG if args.verbose else logging.WARNING)

    if args.command == "demo":
        return run_demo()
    if not (args.ae_version or args.afterfx):
        parser.error("give --ae-version or --afterfx")
    host = _host(args)
    try:
        if args.command == "ping":
            result = host.ping()
            out.write(json.dumps(result) + "\n" if args.json else "After Effects %s\n" % result["hostVersion"])
            return 0
        if args.command == "snapshot":
            snap = host.snapshot()
            if args.json:
                out.write(json.dumps(snap, indent=2) + "\n")
            else:
                _print_snapshot(snap, out)
            return 0
        presets = load_settings().render_presets()
        preset = args.preset or (presets[0][1] if presets else None)
        checks = host.self_test(output_folder=args.output_folder or tempfile.gettempdir(), preset_path=preset)
        if args.json:
            out.write(json.dumps(checks, indent=2) + "\n")
        else:
            for check in checks:
                out.write("%s  %-50s expected %-14s got %s\n" % (
                    "ok  " if check["ok"] else "FAIL", check["name"], check["expected"], check["actual"]))
        return 0 if checks and all(c["ok"] for c in checks) else 1
    except base.HostError as error:
        out.write("Error: %s\n" % error)
        return 2
