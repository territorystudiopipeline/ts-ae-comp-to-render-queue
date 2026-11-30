# Copyright (c) 2026 Territory Studio
"""
Run ExtendScript in the open After Effects.

This module has no Qt and no AYON dependency, so it is safe to call from a worker thread.

How a run works (same approach as the Scene FX Manager):

* A small bootstrap ``.jsx`` is written to a temp folder. It puts the arguments on
  ``$.global.TS_JSX_ARGS``, runs the real script with ``$.evalFile`` and writes a JSON result
  file: ``ok`` / ``error`` / ``warnings``, plus ``value`` when the script stores JSON text in
  ``$.global.TS_JSX_RESULT``.
* A *deliver* function gets the bootstrap to After Effects: ``AfterFX.com -ro <bootstrap>``
  (:func:`afterfx_deliver`), or AYON's panel connection (transports.AyonStubTransport).
* Python reads the result file and raises :class:`AfterFXError` if the script failed, threw,
  never ran (usually a modal dialog open in After Effects) or timed out.
"""
import glob
import json
import logging
import os
import shutil
import subprocess
import tempfile
import threading
import time

from ..base import HostError

logger = logging.getLogger(__name__)

# The ExtendScript files shipped with the package.
JSX_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "jsx")

DEFAULT_TIMEOUT = 300

# After Effects only runs one script at a time, so never send two at once.
_RUN_LOCK = threading.Lock()

# Major versions whose install folder is not "Adobe After Effects <2000 + major>".
_LEGACY_FOLDER_NAMES = {
    "16": "Adobe After Effects CC 2019",
    "17": "Adobe After Effects 2020",
    "18": "Adobe After Effects 2021",
}


class AfterFXError(HostError):
    """Raised when a script could not be run in After Effects or reported a failure."""


def install_folder_name(ae_version):
    """
    The install folder name for an After Effects version string such as ``"25.2x13"``.

    :param str ae_version: ``app.version`` as reported by After Effects.
    :returns: e.g. ``"Adobe After Effects 2025"``, or None if the version can't be read.
    """
    major = str(ae_version or "").split(".")[0].split("x")[0].strip()
    if not major.isdigit():
        return None
    if major in _LEGACY_FOLDER_NAMES:
        return _LEGACY_FOLDER_NAMES[major]
    if int(major) >= 22:
        return "Adobe After Effects %d" % (2000 + int(major))
    return None


def find_afterfx(ae_version, override_path=None):
    """
    Find the ``AfterFX.com`` that matches the running After Effects.

    The matching version matters: ``-ro`` launches the executable it is given, so a
    different version would start a second After Effects instead of talking to the
    open one. If no exact match is found this raises rather than guessing.

    :param str ae_version: ``app.version`` of the running After Effects.
    :param str override_path: Explicit path from the ``afterfx_path`` setting.
    :returns: Absolute path to ``AfterFX.com``.
    :raises AfterFXError: If it can't be found.
    """
    if override_path:
        override_path = os.path.expandvars(os.path.expanduser(override_path))
        if os.path.isfile(override_path):
            return override_path
        raise AfterFXError("The afterfx_path setting points to a missing file: %s" % override_path)

    if os.name != "nt":
        raise AfterFXError(
            "Running ExtendScript through AfterFX.com is only supported on Windows. "
            "Set the afterfx_path setting to override."
        )

    folder_name = install_folder_name(ae_version)
    if not folder_name:
        raise AfterFXError("Could not work out the After Effects install folder from version '%s'." % ae_version)

    roots = []
    for var in ("ProgramW6432", "ProgramFiles", "ProgramFiles(x86)"):
        value = os.environ.get(var)
        if value and value not in roots:
            roots.append(value)
    if r"C:\Program Files" not in roots:
        roots.append(r"C:\Program Files")

    tried = []
    for root in roots:
        candidate = os.path.join(root, "Adobe", folder_name, "Support Files", "AfterFX.com")
        tried.append(candidate)
        if os.path.isfile(candidate):
            return candidate

    # Last resort: an install with a suffix, e.g. "Adobe After Effects 2025 (Beta)".
    for root in roots:
        pattern = os.path.join(root, "Adobe", folder_name + "*", "Support Files", "AfterFX.com")
        matches = sorted(glob.glob(pattern))
        if len(matches) == 1:
            return matches[0]

    raise AfterFXError("AfterFX.com not found. Looked in:\n  %s" % "\n  ".join(tried))


def _js_string(value):
    """A JavaScript string literal for ``value`` (JSON string literals are valid JS)."""
    return json.dumps(str(value), ensure_ascii=True)


def build_bootstrap(script_path, args, result_path):
    """
    The bootstrap ExtendScript that passes ``args`` to ``script_path`` and records the outcome.

    Kept free of ``JSON`` in ExtendScript so it works whether or not the host has it. A script
    that returns data stores it as JSON text in ``$.global.TS_JSX_RESULT``; it's written into
    the result file as is.
    """
    script_path = script_path.replace("\\", "/")
    result_path = result_path.replace("\\", "/")
    args_literal = json.dumps(args if args is not None else {}, ensure_ascii=True)

    return """// Generated by ts_ae_comp_to_render_queue. Safe to delete.
(function () {
    function esc(s) {
        return String(s).replace(/\\\\/g, "\\\\\\\\").replace(/"/g, '\\\\"')
                        .replace(/\\r/g, "\\\\r").replace(/\\n/g, "\\\\n");
    }
    function writeResult(ok, error, value) {
        var warnings = $.global.TS_JSX_WARNINGS || [];
        var parts = [];
        for (var i = 0; i < warnings.length; i++) {
            parts.push('"' + esc(warnings[i]) + '"');
        }
        var text = '{"ok": ' + (ok ? 'true' : 'false') +
                   ', "error": "' + esc(error || "") + '"' +
                   ', "warnings": [' + parts.join(", ") + ']' +
                   ', "value": ' + (typeof value === "string" ? value : 'null') + '}';
        var f = new File(%(result)s);
        f.encoding = "UTF-8";
        if (f.open("w")) {
            f.write(text);
            f.close();
        }
    }
    $.global.TS_JSX_ARGS = %(args)s;
    $.global.TS_JSX_WARNINGS = [];
    $.global.TS_JSX_RESULT = undefined;
    try {
        $.evalFile(new File(%(script)s));
        writeResult(true, "", $.global.TS_JSX_RESULT);
    } catch (e) {
        writeResult(false, e.toString() + (e.line ? " (line " + e.line + ")" : ""), null);
    } finally {
        $.global.TS_JSX_ARGS = undefined;
        $.global.TS_JSX_WARNINGS = undefined;
        $.global.TS_JSX_RESULT = undefined;
    }
})();
""" % {
        "result": _js_string(result_path),
        "args": args_literal,
        "script": _js_string(script_path),
    }


def afterfx_deliver(afterfx_path, log=None):
    """
    A deliver function that runs the bootstrap with ``AfterFX.com -ro``.

    :returns: ``deliver(bootstrap_path, result_path, timeout, script_name)``.
    """
    log = log or logger

    def deliver(bootstrap_path, result_path, timeout, script_name):
        command = [afterfx_path, "-ro", bootstrap_path]
        kwargs = {"capture_output": True, "text": True, "timeout": timeout}
        if os.name == "nt":
            kwargs["creationflags"] = getattr(subprocess, "CREATE_NO_WINDOW", 0x08000000)
        start = time.time()
        try:
            completed = subprocess.run(command, **kwargs)
        except subprocess.TimeoutExpired:
            raise AfterFXError(
                "After Effects did not finish %s within %s seconds. Close any open dialog "
                "in After Effects and try again." % (script_name, timeout)
            )
        except OSError as exc:
            raise AfterFXError("Could not start %s: %s" % (afterfx_path, exc))

        # AfterFX.com normally waits for the script, but give the result file time to appear in
        # case it hands over and returns early. A non-zero exit means the script was most likely
        # never delivered, so only wait briefly then.
        wait_until = start + timeout if completed.returncode == 0 else time.time() + 2
        while not os.path.isfile(result_path) and time.time() < wait_until:
            time.sleep(0.25)

        if completed.returncode != 0:
            log.warning("AfterFX.com exited with code %s\nstdout: %s\nstderr: %s",
                        completed.returncode, completed.stdout, completed.stderr)
        if not os.path.isfile(result_path):
            raise AfterFXError(
                "After Effects did not run %s (exit code %s). Close any open dialog in After "
                "Effects and try again.\n%s" % (
                    script_name, completed.returncode,
                    (completed.stderr or completed.stdout or "").strip(),
                )
            )

    return deliver


def run_bootstrapped(script_path, args, deliver, timeout=DEFAULT_TIMEOUT, strict=True, log=None):
    """
    Run ``script_path`` in the open After Effects through ``deliver`` and wait for it.

    Thread safe (runs are serialised) and Qt free.

    :param str script_path: The ``.jsx`` to run.
    :param args: JSON-serialisable value exposed to the script as ``$.global.TS_JSX_ARGS``.
    :param deliver: ``deliver(bootstrap_path, result_path, timeout, script_name)``; raises
        AfterFXError when the script couldn't be delivered.
    :param int timeout: Seconds to wait for After Effects.
    :param bool strict: Treat warnings the script recorded as a failure.
    :param log: Logger-like object to use (in a worker thread, one that is safe there).
    :returns: ``(value, warnings)``: the script's TS_JSX_RESULT (parsed JSON, or None) and the
        warnings it recorded.
    :raises AfterFXError: On any failure.
    """
    log = log or logger
    if not os.path.isfile(script_path):
        raise AfterFXError("JSX script not found: %s" % script_path)
    timeout = timeout or DEFAULT_TIMEOUT
    script_name = os.path.basename(script_path)

    temp_dir = tempfile.mkdtemp(prefix="ts_ae_rq_")
    bootstrap_path = os.path.join(temp_dir, "bootstrap.jsx")
    result_path = os.path.join(temp_dir, "result.json")
    keep_temp = False

    try:
        with open(bootstrap_path, "w", encoding="utf-8") as handle:
            handle.write(build_bootstrap(script_path, args, result_path))

        log.debug("Running in After Effects: %s", script_name)
        start = time.time()
        with _RUN_LOCK:
            try:
                deliver(bootstrap_path, result_path, timeout, script_name)
            except AfterFXError:
                keep_temp = True
                raise

        if not os.path.isfile(result_path):
            keep_temp = True
            raise AfterFXError("After Effects did not run %s. Close any open dialog in After "
                               "Effects and try again." % script_name)

        with open(result_path, "r", encoding="utf-8-sig") as handle:
            try:
                result = json.load(handle)
            except ValueError as error:
                keep_temp = True
                raise AfterFXError("%s returned a result that isn't valid JSON: %s" % (script_name, error))

        warnings = result.get("warnings") or []
        for warning in warnings:
            log.warning("%s: %s", script_name, warning)

        if not result.get("ok"):
            raise AfterFXError("%s failed: %s" % (script_name, result.get("error")))
        if strict and warnings:
            raise AfterFXError("%s reported problems:\n%s" % (script_name, "\n".join(warnings)))

        log.debug("%s finished in %.1fs", script_name, time.time() - start)
        return result.get("value"), warnings

    finally:
        if keep_temp:
            log.debug("Kept After Effects run files for debugging: %s", temp_dir)
        else:
            shutil.rmtree(temp_dir, ignore_errors=True)


def run_script(afterfx_path, script_path, args=None, timeout=DEFAULT_TIMEOUT, strict=True, log=None):
    """
    Run ``script_path`` with ``AfterFX.com -ro`` and wait for it (the manifest scripts).

    :returns: The list of warnings the script recorded.
    :raises AfterFXError: On any failure.
    """
    _, warnings = run_bootstrapped(script_path, args, afterfx_deliver(afterfx_path, log),
                                   timeout=timeout, strict=strict, log=log)
    return warnings
