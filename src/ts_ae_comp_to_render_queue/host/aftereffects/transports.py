"""
Ways of getting a script into the open After Effects.

Both run the same bootstrap (afterfx.build_bootstrap) and read the same result file, so the JSX
library behaves the same whichever is used:

- AyonStubTransport: AYON's After Effects panel connection (``stub.run_jsx_file``). No process
  start-up; the default inside AYON. The stub is passed in, so this module doesn't import AYON.
- AfterFXComTransport: ``AfterFX.com -ro``. Works without the AYON panel (tests against a real
  After Effects, the command line).
"""
import logging

from . import afterfx

logger = logging.getLogger(__name__)


class Transport(object):
    """Runs a script with arguments and returns ``(value, warnings)``."""

    name = "abstract"
    timeout = afterfx.DEFAULT_TIMEOUT

    def deliver(self, bootstrap_path, result_path, timeout, script_name):
        raise NotImplementedError

    def run(self, script_path, args=None, timeout=None, strict=True, log=None):
        return afterfx.run_bootstrapped(script_path, args, self.deliver,
                                        timeout=timeout or self.timeout, strict=strict, log=log)


class AfterFXComTransport(Transport):
    """``AfterFX.com -ro``: one After Effects command-line run per call."""

    name = "afterfx"

    def __init__(self, ae_version=None, afterfx_path=None, timeout=None, log=None):
        self.ae_version = ae_version
        self.afterfx_path = afterfx_path
        self.timeout = timeout or afterfx.DEFAULT_TIMEOUT
        self.log = log or logger
        self._resolved = None

    def resolve(self):
        """The AfterFX.com to run (found once from the After Effects version, or the override)."""
        if self._resolved is None:
            self._resolved = afterfx.find_afterfx(self.ae_version, self.afterfx_path)
        return self._resolved

    def deliver(self, bootstrap_path, result_path, timeout, script_name):
        afterfx.afterfx_deliver(self.resolve(), self.log)(bootstrap_path, result_path, timeout, script_name)


class AyonStubTransport(Transport):
    """
    AYON's After Effects panel (``ayon_aftereffects.api.get_stub()``): the panel evaluates the
    bootstrap with ``$.evalFile``. The call returns when the script has finished.
    """

    name = "ayon"

    def __init__(self, stub, timeout=None):
        self.stub = stub
        self.timeout = timeout or afterfx.DEFAULT_TIMEOUT

    def deliver(self, bootstrap_path, result_path, timeout, script_name):
        try:
            self.stub.run_jsx_file(bootstrap_path)
        except Exception as error:  # the stub raises ValueError, or connection errors
            raise afterfx.AfterFXError("The AYON After Effects panel could not run %s: %s"
                                       % (script_name, error))
