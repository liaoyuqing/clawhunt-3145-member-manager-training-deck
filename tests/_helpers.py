import os
import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]


def run_script(script: str, *args: str) -> subprocess.CompletedProcess:
    """Run a repo script with UTF-8 IO: -X utf8 is an interpreter flag, not an

    environment variable, so the suite does not depend on the caller's locale or
    on a temporary PYTHONIOENCODING export.
    """
    return subprocess.run(
        [sys.executable, "-X", "utf8", str(ROOT / "scripts" / script), *args],
        capture_output=True, text=True, encoding="utf-8", errors="replace",
        cwd=str(ROOT), timeout=300,
    )
