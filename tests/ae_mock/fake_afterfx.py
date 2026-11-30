#!/usr/bin/env python3
"""
A fake ``AfterFX.com`` for tests: ``fake_afterfx.py -ro <script.jsx>`` runs the script on the mock
After Effects, with the project state read from and written back to $FAKE_AFTERFX_STATE.
Set $FAKE_AFTERFX_FAIL to exit with an error without running anything.
"""
import json
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
sys.path.insert(0, os.path.join(os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__)))), "src"))

from ae_mock import MockAE  # noqa: E402


def main(argv):
    if os.environ.get("FAKE_AFTERFX_FAIL"):
        sys.stderr.write("could not connect to After Effects\n")
        return 3
    if len(argv) != 3 or argv[1] != "-ro":
        sys.stderr.write("usage: fake_afterfx.py -ro script.jsx\n")
        return 2
    state_path = os.environ["FAKE_AFTERFX_STATE"]
    with open(state_path, encoding="utf-8") as handle:
        mock = MockAE(json.load(handle))
    mock.deliver(argv[2], None, 0, os.path.basename(argv[2]))
    with open(state_path, "w", encoding="utf-8") as handle:
        json.dump(mock.state, handle)
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv))
