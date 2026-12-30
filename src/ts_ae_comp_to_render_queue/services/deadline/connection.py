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

The Web Service also needs a login. It's the one CookBook submits with
(``cookbook.deadline_credentials``): the ``deadline-webservice`` credential in Windows Credential
Manager, else the studio's shared credentials file. CookBook must be in the rez resolve for it.
"""
import logging
import os

from ...settings import resolve_package_path


log = logging.getLogger(__name__)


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


def web_service_login():
    """The Deadline Web Service login, from CookBook's lookup.

    Returns:
        tuple: (username, password), or None if CookBook isn't available or has no login.
    """
    try:
        from cookbook.deadline_credentials import get_deadline_login
    except ImportError:
        log.warning("CookBook isn't available, so there's no Deadline Web Service login to use.")
        return None
    login = get_deadline_login()
    if login is None:
        log.warning("No Deadline Web Service login found (Credential Manager or the shared "
                    "credentials file).")
    return login


def connect(connection, connect_module=None, login=web_service_login):
    """
    A DeadlineConnect connection for these settings, logged in to the Web Service.

    :param connection: from connection_settings().
    :param connect_module: Deadline.DeadlineConnect (tests pass a stand-in).
    :param login: returns (username, password) or None (tests pass a stand-in).
    :raises DeadlineConnectionError: settings that can't work (missing host, missing CA file, a
        DeadlineConnect without TLS support).
    """
    deadline = _connect(connection, connect_module)
    credentials = login()
    if credentials:
        deadline.SetAuthenticationCredentials(credentials[0], credentials[1])
    return deadline


def _connect(connection, connect_module):
    """The DeadlineConnect connection, before logging in. See connect()."""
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
