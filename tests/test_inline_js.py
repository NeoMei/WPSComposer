"""Portable JS native-range regressions; no WPS process is launched."""
from pathlib import Path
import subprocess


def test_inline_js_native_ranges():
    root = Path(__file__).resolve().parents[1]
    subprocess.run(
        ["node", str(root / "tests/macos_probe/js/inline-formatting.test.cjs")],
        cwd=root,
        check=True,
        capture_output=True,
        text=True,
    )
