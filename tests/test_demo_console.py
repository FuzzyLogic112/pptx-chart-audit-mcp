"""Exercise the actual demo on redirected Windows-style and UTF-8 stdout."""
import json
import os
import subprocess
import sys
from pathlib import Path

import pytest


@pytest.mark.parametrize("encoding", ["cp1252", "utf-8"])
def test_redirected_demo_json_roundtrips(encoding):
    root = Path(__file__).resolve().parents[1]
    result = subprocess.run(
        [sys.executable, "examples/run_mcp_demo.py"],
        cwd=root,
        env={**os.environ, "PYTHONIOENCODING": encoding + ":strict"},
        capture_output=True,
        check=True,
        timeout=90,
    )
    output = result.stdout.decode(encoding)
    assert "6月" in json.loads(output)["list_charts_first_chart"]["categories"]
    if encoding == "utf-8":
        assert "6月" in output
