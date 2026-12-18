"""
How the tool reaches the Deadline Web Service: one place for host, port and TLS, used by the
submission (submit.py) and the job monitor (jobs.py). No Qt.

Settings (settings_defaults.json, overridable per studio/site with TS_COMP_TO_RQ_SETTINGS):

``deadline_host`` / ``deadline_port``
    The Web Service address.
``deadline_use_tls``
    Connect over HTTPS. Needs a DeadlineConnect with TLS support (Deadline 10.1.x and later).
``deadline_ca_cert``
    The CA certificate (.crt/.pem) that signed the Web Service's certificate. Empty: the system's
    trusted CAs. May use ``{package_root}`` and environment variables (``$VAR``, ``%VAR%``).
``deadline_verify_tls``
    Check the Web Service's certificate (default true). Turn it off only to diagnose a
    certificate problem: it lets anything pretending to be the farm accept submissions.
"""
import os

from ...settings import resolve_package_path


class DeadlineConnectionError(RuntimeError):
    """The Deadline connection settings can't be used."""


def connection_settings(settings):
    """The Deadline connection values from the tool's settings, as a plain dict."""
    ca_cert = settings.get("deadline_ca_cert") or ""
    if ca_cert:
        ca_cert = resolve_package_path(os.path.expandvars(os.path.expanduser(ca_cert)))
    return {
        "host": settings.get("deadline_host"),
        "port": settings.get("deadline_port"),
        "use_tls": bool(settings.get("deadline_use_tls", False)),
        "ca_cert": ca_cert,
        "verify_tls": bool(settings.get("deadline_verify_tls", True)),
    }


def describe(connection):
    """'https://host:port' for messages and logs."""
    scheme = "https" if connection.get("use_tls") else "http"
    return "%s://%s:%s" % (scheme, connection.get("host"), connection.get("port"))


def connect(connection, connect_module=None):
    """
    A DeadlineConnect connection for these settings.

    :param connection: from connection_settings().
    :param connect_module: Deadline.DeadlineConnect (tests pass a stand-in).
    :raises DeadlineConnectionError: settings that can't work (missing host, missing CA file, a
        DeadlineConnect without TLS support).
    """
    if not connection.get("host") or not connection.get("port"):
        raise DeadlineConnectionError("No Deadline Web Service host/port in the settings.")
    if connect_module is None:
        import Deadline.DeadlineConnect as connect_module

    host, port = connection["host"], int(connection["port"])
    if not connection.get("use_tls"):
        return connect_module.DeadlineCon(host, port)

    ca_cert = connection.get("ca_cert") or None
    if ca_cert and not os.path.isfile(ca_cert):
        raise DeadlineConnectionError("Deadline CA certificate not found: %s" % ca_cert)
    try:
        return connect_module.DeadlineCon(host, port, useTls=True, caCert=ca_cert,
                                          insecure=not connection.get("verify_tls", True))
    except TypeError:
        raise DeadlineConnectionError(
            "This Deadline package's DeadlineConnect can't use TLS (%s). Use the "
            "DeadlineConnect from Deadline 10.1 or later." % describe(connection))
