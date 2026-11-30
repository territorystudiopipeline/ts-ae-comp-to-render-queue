"""
The JSX library and the ways of running it:

- the library stays ES3 with no JSON object (AfterFX.com runs the legacy ExtendScript engine);
- the bootstrap reports values, script errors and warnings;
- AyonStubTransport (with a stand-in for AYON's stub);
- AfterFXComTransport end to end, with a fake AfterFX.com that runs the bootstrap on the mock.
"""
import json
import os
import re
import sys

import pytest

from ts_ae_comp_to_render_queue.host import base
from ts_ae_comp_to_render_queue.host.aftereffects import afterfx
from ts_ae_comp_to_render_queue.host.aftereffects.host import LIBRARY, AEHost
from ts_ae_comp_to_render_queue.host.aftereffects.transports import AfterFXComTransport, AyonStubTransport
from ts_ae_comp_to_render_queue.testing.demo_project import demo_state

pytest.importorskip("dukpy")
from ae_mock import MockAE  # noqa: E402

FAKE_AFTERFX = os.path.join(os.path.dirname(os.path.abspath(__file__)), "ae_mock", "fake_afterfx.py")
ES3_FORBIDDEN_WORDS = {"let", "const", "class", "JSON", "forEach", "indexOf", "keys", "isArray"}


def _code_tokens(source):
    """Identifiers and punctuators outside comments, strings and regex literals (rough, but enough
    to catch ES5+ syntax creeping in when esprima isn't installed)."""
    source = re.sub(r"/\*.*?\*/", " ", source, flags=re.S)
    source = re.sub(r"//[^\n]*", " ", source)
    source = re.sub(r'"(?:\\.|[^"\\])*"' + r"|'(?:\\.|[^'\\])*'", '""', source)
    return set(re.findall(r"[A-Za-z_$][\w$]*|=>|\.\.\.|`", source))


def test_library_is_es3():
    source = open(LIBRARY, encoding="utf-8").read()
    tokens = _code_tokens(source)
    assert not tokens & ES3_FORBIDDEN_WORDS
    assert not tokens & {"=>", "...", "`"}
    esprima = pytest.importorskip("esprima")
    parsed = esprima.tokenize(source)
    words = {t.value for t in parsed if t.type in ("Keyword", "Identifier")}
    assert not words & ES3_FORBIDDEN_WORDS
    assert not any(t.value in ("=>", "...") for t in parsed if t.type == "Punctuator")


# ---------------------------------------------------------------- bootstrap

def write_script(tmp_path, text):
    path = tmp_path / "script.jsx"
    path.write_text(text, encoding="utf-8")
    return str(path)


def mock_deliver(state=None):
    return MockAE(state or demo_state()).deliver


def test_value_and_args_round_trip(tmp_path):
    script = write_script(tmp_path, '$.global.TS_JSX_RESULT = "{\\"echo\\": " + $.global.TS_JSX_ARGS.n + "}";')
    value, warnings = afterfx.run_bootstrapped(script, {"n": 41}, mock_deliver())
    assert (value, warnings) == ({"echo": 41}, [])


def test_script_without_a_result_returns_none(tmp_path):
    script = write_script(tmp_path, "var x = 1;")
    assert afterfx.run_bootstrapped(script, None, mock_deliver()) == (None, [])


def test_script_errors_raise(tmp_path):
    script = write_script(tmp_path, 'throw new Error("boom");')
    with pytest.raises(afterfx.AfterFXError, match="boom"):
        afterfx.run_bootstrapped(script, None, mock_deliver())


def test_warnings_fail_only_when_strict(tmp_path):
    script = write_script(tmp_path, '$.global.TS_JSX_WARNINGS.push("careful");')
    with pytest.raises(afterfx.AfterFXError, match="careful"):
        afterfx.run_bootstrapped(script, None, mock_deliver())
    assert afterfx.run_bootstrapped(script, None, mock_deliver(), strict=False) == (None, ["careful"])


def test_a_script_that_never_ran_raises(tmp_path):
    script = write_script(tmp_path, "var x = 1;")
    with pytest.raises(afterfx.AfterFXError, match="did not run"):
        afterfx.run_bootstrapped(script, None, lambda *args: None)


def test_unknown_request_raises():
    host = MockAE(demo_state()).host
    with pytest.raises(afterfx.AfterFXError, match="Unknown request"):
        host._call("reformat")


def test_afterfx_error_is_a_host_error():
    assert issubclass(afterfx.AfterFXError, base.HostError)


# ---------------------------------------------------------------- transports

class FakeStub(object):
    """Stands in for ayon_aftereffects' stub: run_jsx_file evaluates a file in After Effects."""

    def __init__(self, mock, error=None):
        self.mock = mock
        self.error = error
        self.paths = []

    def run_jsx_file(self, path):
        self.paths.append(path)
        if self.error:
            raise ValueError(self.error)
        self.mock.deliver(path, None, 0, os.path.basename(path))
        return {}


def test_ayon_stub_transport():
    mock = MockAE(demo_state())
    host = AEHost(AyonStubTransport(FakeStub(mock)))
    assert host.ping() == {"hostVersion": "26.0x15"}
    loc = {"index": 1, "compId": 101}
    host.execute([base.op(base.OP_SET_COMMENT, item=loc, comment="via AYON")])
    assert mock.state["queue"][0]["comment"] == "via AYON"


def test_ayon_stub_errors_raise():
    host = AEHost(AyonStubTransport(FakeStub(MockAE(demo_state()), error="Not connected")))
    with pytest.raises(afterfx.AfterFXError, match="AYON After Effects panel could not run.*Not connected"):
        host.snapshot()


@pytest.fixture
def fake_afterfx(tmp_path, monkeypatch):
    if sys.platform.startswith("win"):
        pytest.skip("the fake AfterFX.com is a POSIX script")
    state_path = tmp_path / "state.json"
    state_path.write_text(json.dumps(demo_state()), encoding="utf-8")
    monkeypatch.setenv("FAKE_AFTERFX_STATE", str(state_path))
    return state_path


def test_afterfx_com_transport_end_to_end(fake_afterfx):
    host = AEHost(AfterFXComTransport(afterfx_path=FAKE_AFTERFX, timeout=60))
    assert host.snapshot()["items"][0]["compId"] == 101
    host.execute([base.op(base.OP_SET_COMMENT, item={"index": 1, "compId": 101}, comment="via AfterFX.com")])
    assert json.loads(fake_afterfx.read_text())["queue"][0]["comment"] == "via AfterFX.com"


def test_afterfx_com_failure_is_reported(fake_afterfx, monkeypatch):
    monkeypatch.setenv("FAKE_AFTERFX_FAIL", "1")
    host = AEHost(AfterFXComTransport(afterfx_path=FAKE_AFTERFX, timeout=60))
    with pytest.raises(afterfx.AfterFXError, match="did not run.*exit code 3"):
        host.snapshot()


def test_afterfx_com_needs_a_known_install():
    transport = AfterFXComTransport(ae_version="not a version", afterfx_path="/no/such/AfterFX.com")
    with pytest.raises(afterfx.AfterFXError, match="missing file"):
        transport.resolve()


# ---------------------------------------------------------------- self-test and command line

def test_selftest_is_es3():
    from ts_ae_comp_to_render_queue.host.aftereffects.host import SELFTEST
    tokens = _code_tokens(open(SELFTEST, encoding="utf-8").read())
    assert not tokens & (ES3_FORBIDDEN_WORDS | {"=>", "...", "`"})


def test_selftest_passes_on_the_mock_and_cleans_up(tmp_path):
    from ts_ae_comp_to_render_queue.testing.demo_project import PRESET_DIR
    mock = MockAE(demo_state())
    before = (len(mock.state["items"]), len(mock.state["queue"]))
    checks = mock.host.self_test(output_folder=str(tmp_path),
                                 preset_path=PRESET_DIR + "/exr_workingSpace_RGBA.aep")
    assert len(checks) == 17
    assert [c for c in checks if not c["ok"]] == []
    assert (len(mock.state["items"]), len(mock.state["queue"])) == before


def test_command_line(fake_afterfx, capsys):
    import io
    from ts_ae_comp_to_render_queue import cli
    out = io.StringIO()
    assert cli.main(["snapshot", "--afterfx", FAKE_AFTERFX], out=out) == 0
    text = out.getvalue()
    assert "sq010_comp_v003.aep" in text
    assert " 1  sq010_sh010_comp" in text and "frames 1025-1074" in text
    out = io.StringIO()
    assert cli.main(["selftest", "--afterfx", FAKE_AFTERFX], out=out) == 0
    assert "FAIL" not in out.getvalue()
    out = io.StringIO()
    assert cli.main(["ping", "--afterfx", "/no/such/AfterFX.com"], out=out) == 2
    assert out.getvalue().startswith("Error:")
