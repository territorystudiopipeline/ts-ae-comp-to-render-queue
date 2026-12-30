"""The Deadline Web Service connection: settings, TLS arguments and error messages."""
import os

import pytest

from ts_ae_comp_to_render_queue.services.deadline import connection, jobs, submit
from ts_ae_comp_to_render_queue.settings import Settings


class FakeJobs(object):
    def __init__(self, reply):
        self.reply = reply

    def SubmitJob(self, job_attrs, plugin_attrs):
        return self.reply

    def GetJobs(self, job_ids):
        return self.reply


class FakeConnect(object):
    """Stands in for Deadline.DeadlineConnect, recording how DeadlineCon was called."""

    def __init__(self, reply=None, tls_support=True):
        self.calls = []
        self.reply = reply
        self.tls_support = tls_support

    def DeadlineCon(self, host, port, **kwargs):
        if kwargs and not self.tls_support:
            raise TypeError("__init__() got an unexpected keyword argument 'useTls'")
        self.calls.append((host, port, kwargs))
        con = type("Con", (), {})()
        con.Jobs = FakeJobs(self.reply)
        con.SetAuthenticationCredentials = lambda user, password: self.calls.append(("login", user, password))
        return con


def settings(**values):
    data = {"deadline_host": "farm.example", "deadline_port": 4434}
    data.update(values)
    return Settings(data)


def test_defaults_use_the_tls_web_service():
    from ts_ae_comp_to_render_queue.settings import load_settings
    conn = connection.connection_settings(load_settings([]))
    assert (conn["host"], conn["port"], conn["use_tls"], conn["verify_tls"]) == (
        "territory.render.sparkcloud.studio", 4434, True, True)
    assert connection.describe(conn) == "https://territory.render.sparkcloud.studio:4434"


def test_plain_http_keeps_the_old_call():
    fake = FakeConnect()
    connection.connect(connection.connection_settings(settings(deadline_port=8081)), fake)
    assert fake.calls == [("farm.example", 8081, {})]


def test_tls_passes_the_ca_certificate(tmp_path, monkeypatch):
    ca = tmp_path / "farm_ca.crt"
    ca.write_text("cert")
    monkeypatch.setenv("TS_TEST_CERTS", str(tmp_path))
    conn = connection.connection_settings(settings(
        deadline_use_tls=True, deadline_ca_cert="$TS_TEST_CERTS/farm_ca.crt"))
    assert conn["ca_cert"] == os.path.normpath(str(ca))
    fake = FakeConnect()
    connection.connect(conn, fake)
    assert fake.calls == [("farm.example", 4434,
                           {"useTls": True, "caCert": os.path.normpath(str(ca)), "insecure": False})]


def test_tls_without_a_ca_uses_the_system_store_and_can_skip_verification():
    fake = FakeConnect()
    connection.connect(connection.connection_settings(settings(
        deadline_use_tls=True, deadline_verify_tls=False)), fake)
    assert fake.calls[0][2] == {"useTls": True, "caCert": None, "insecure": True}


def test_defaults_trust_the_studio_ca_on_the_project_share(monkeypatch):
    from ts_ae_comp_to_render_queue.settings import load_settings
    monkeypatch.setenv("PROJECTS_ROOT", "X:")
    conn = connection.connection_settings(load_settings([]))
    assert conn["ca_cert"].replace("\\", "/") == "X:/__pipeline/configs/dev_tools/deadline_web_service.ca"


def test_connection_logs_in_to_the_web_service():
    fake = FakeConnect()
    connection.connect(connection.connection_settings(settings()), fake, login=lambda: ("farmuser", "secret"))
    assert fake.calls[1] == ("login", "farmuser", "secret")


def test_without_a_login_it_connects_anyway():
    fake = FakeConnect()
    connection.connect(connection.connection_settings(settings()), fake, login=lambda: None)
    assert len(fake.calls) == 1


def test_login_comes_from_cookbook(monkeypatch):
    import sys
    import types
    credentials = types.ModuleType("cookbook.deadline_credentials")
    credentials.get_deadline_login = lambda: ("farmuser", "secret")
    monkeypatch.setitem(sys.modules, "cookbook", types.ModuleType("cookbook"))
    monkeypatch.setitem(sys.modules, "cookbook.deadline_credentials", credentials)
    assert connection.web_service_login() == ("farmuser", "secret")


def test_without_cookbook_there_is_no_login(monkeypatch):
    import sys
    monkeypatch.setitem(sys.modules, "cookbook.deadline_credentials", None)
    assert connection.web_service_login() is None


def test_no_reply_points_at_the_certificate(monkeypatch):
    fake = FakeConnect(reply=None)
    monkeypatch.setattr(connection, "connect", lambda conn: fake.DeadlineCon(conn["host"], conn["port"]))
    with pytest.raises(Exception, match=r"4434\): no reply. Check the Web Service's certificate"):
        submit.submit_job(connection.connection_settings(settings()), {}, {})


def test_missing_ca_file_is_reported():
    conn = connection.connection_settings(settings(deadline_use_tls=True,
                                                   deadline_ca_cert="/nowhere/ca.crt"))
    with pytest.raises(connection.DeadlineConnectionError, match="CA certificate not found"):
        connection.connect(conn, FakeConnect())


def test_old_deadlineconnect_without_tls_is_reported():
    conn = connection.connection_settings(settings(deadline_use_tls=True))
    with pytest.raises(connection.DeadlineConnectionError, match="can't use TLS"):
        connection.connect(conn, FakeConnect(tls_support=False))


def test_missing_host_is_reported():
    with pytest.raises(connection.DeadlineConnectionError, match="host/port"):
        connection.connect(connection.connection_settings(Settings({})), FakeConnect())


def test_submission_error_names_the_server(monkeypatch):
    fake = FakeConnect(reply="Error: 401 Unauthorized")
    monkeypatch.setattr(connection, "connect", lambda conn: fake.DeadlineCon(conn["host"], conn["port"]))
    conn = connection.connection_settings(settings(deadline_use_tls=True))
    with pytest.raises(Exception, match=r"https://farm.example:4434\): Error: 401"):
        submit.submit_job(conn, {}, {})


def test_job_fetch_uses_the_same_connection(monkeypatch):
    fake = FakeConnect(reply=[])
    monkeypatch.setattr(connection, "connect", lambda conn: fake.DeadlineCon(conn["host"], conn["port"]))
    result = jobs.fetch_jobs(connection.connection_settings(settings()), ["abc"])
    assert result["abc"]["state"] == jobs.NOT_FOUND
    assert fake.calls[0][:2] == ("farm.example", 4434)
