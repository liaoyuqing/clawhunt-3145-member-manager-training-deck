"""Run every check and store its real output under evidence/.

Output is sanitised: absolute paths and Windows drive letters are replaced, so
the logs can live in the repository without leaking where they were produced.

Usage:  python scripts/collect_evidence.py
"""

from __future__ import annotations

import hashlib
import re
import shutil
import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
EVIDENCE = ROOT / "evidence"
MANIFEST_REL = "scripts/verify_manifest.json"

DRIVE_RE = re.compile(r"(?<![A-Za-z])[A-Za-z]:[\\/][^\s\"'\n]*")
ROOT_RE = re.compile(re.escape(str(ROOT)), re.IGNORECASE)
# pytest prints the wall time ("46 passed, 5 warnings in 6.12s"). Wall time is
# the only part of a green run that differs between runs, and a log that is hashed
# into the manifest has to be byte-identical when reproduced. The duration is
# therefore replaced, like absolute paths are; the counts stay verbatim.
DURATION_RE = re.compile(r" in \d+\.\d+s")


def sanitise(text: str) -> str:
    text = ROOT_RE.sub(".", text)
    text = DRIVE_RE.sub("<path>", text)
    # Only the duration token is replaced; spacing and counts stay untouched.
    text = DURATION_RE.sub(" in <elapsed>s", text)
    return text.replace("\\", "/")


def run(name: str, args: list[str]) -> int:
    # Drop bytecode caches so the tree stays byte-identical to what the manifest
    # hashed (pyc timestamps would otherwise add files after the build).
    for cache in ROOT.rglob("__pycache__"):
        shutil.rmtree(cache, ignore_errors=True)
    # The evidence order below is a fixed point: the manifest is written after
    # every file it hashes (deck, logs, assets) and only the manifest itself is
    # excluded. The logs this script writes are byte-stable (paths and pytest
    # durations are normalised), so a second run reproduces the same hashes and
    # the pytest assertions on the manifest pass. See README.

    # -X utf8 is an interpreter flag (not an environment variable): the logs are
    # UTF-8 on any console codepage without exporting PYTHONIOENCODING.
    proc = subprocess.run(
        [sys.executable, "-X", "utf8", *args],
        cwd=str(ROOT), capture_output=True, text=True,
        encoding="utf-8", errors="replace",
        timeout=900,
    )
    body = (proc.stdout or "") + (proc.stderr or "")
    # Logs are written as UTF-8; decode the console stream as UTF-8 too, not cp936.
    header = "$ python " + " ".join(args) + f"\nexit_code={proc.returncode}\n\n"
    EVIDENCE.mkdir(exist_ok=True)
    (EVIDENCE / f"{name}.log").write_text(sanitise(header + body), encoding="utf-8")
    for cache in ROOT.rglob("__pycache__"):
        shutil.rmtree(cache, ignore_errors=True)
    print(f"{name:28s} exit={proc.returncode}  lines={body.count(chr(10))}")
    return proc.returncode


def asset_report() -> None:
    lines = ["$ asset inventory", ""]
    # Sizes only: LibreOffice re-export rewrites timestamps inside the deck, so
    # its sha256 changes on every rebuild. The pinned hashes for the submission
    # live in scripts/verify_manifest.json, which describes one specific commit.
    for rel in ("deck/member-manager-training-deck.pptx",
                "deck/member-manager-training-deck.pdf",
                "assets/wireframe-member-profile.svg",
                "assets/wireframe-member-profile.png"):
        path = ROOT / rel
        lines.append(f"{rel:52s} {path.stat().st_size:>10,} bytes  "
                     f"(sha256 changes on rebuild; see scripts/verify_manifest.json)")
    from PIL import Image

    with Image.open(ROOT / "assets" / "wireframe-member-profile.png") as img:
        lines.append(f"preview size: {img.size[0]}x{img.size[1]}")
        colors = len(img.convert("RGB").getcolors(maxcolors=3200 * 2000 * 4) or [])
        lines.append(f"preview distinct colours: {colors}")
    from pptx import Presentation

    prs = Presentation(str(ROOT / "deck" / "member-manager-training-deck.pptx"))
    notes = sum(
        1 for s in prs.slides
        if s.has_notes_slide and s.notes_slide.notes_text_frame.text.strip()
    )
    lines.append(f"slides: {len(prs.slides)}  slides_with_notes: {notes}")
    (EVIDENCE / "assets.log").write_text(sanitise("\n".join(lines) + "\n"), encoding="utf-8")
    print("assets.log written")


def main() -> int:
    codes = []
    codes.append(run("build", ["scripts/build_deck.py"]))
    # The deliverable render is the Chromium path (optional dependency); it is
    # logged separately so the contract line sits next to the fallback smoke.
    codes.append(run("wireframe", ["scripts/render_wireframe.py"]))
    codes.append(run("wireframe-smoke", ["scripts/render_wireframe.py", "--smoke"]))
    codes.append(run("check_deck", ["scripts/check_deck.py"]))
    codes.append(run("check_content_safety", ["scripts/check_content_safety.py"]))
    codes.append(run("check_fiction", ["scripts/check_fiction.py"]))
    # Every file the manifest hashes must exist before the manifest is written:
    # assets.log is produced here, not after the manifest.
    asset_report()
    # The manifest cannot hash the log that prints its own bytes, so the log is
    # produced in --log-only mode (same stable contract line, no manifest write)
    # and the manifest is written immediately afterwards. pytest then sees a
    # manifest that matches the tree byte for byte; the final write below
    # refreshes it once more for the logs pytest itself produces.
    codes.append(run("verify_manifest",
                     ["scripts/fetch_and_verify.py", "--write-manifest", "--log-only"]))
    for cache in ROOT.rglob("__pycache__"):
        shutil.rmtree(cache, ignore_errors=True)
    manifest = subprocess.run(
        [sys.executable, "-X", "utf8", "scripts/fetch_and_verify.py", "--write-manifest"],
        cwd=str(ROOT), capture_output=True, text=True, encoding="utf-8",
        errors="replace", timeout=900,
    )
    print(f"{'manifest_after_log':28s} exit={manifest.returncode}")
    if manifest.returncode != 0:
        codes.append(manifest.returncode)
    # -p no:randomly: the suite is order-independent, but pytest-randomly makes
    # the warnings summary (and therefore this log, which the manifest hashes)
    # change with every run. Pinning the plugin off keeps the log byte-stable;
    # the flag is harmless when the plugin is not installed.
    codes.append(run("pytest", ["-m", "pytest", "-q", "-o", "addopts=", "-p", "no:randomly"]))
    # Final refresh: pytest writes __pycache__ files that the build already
    # removed, so the manifest must be rebuilt once more after the last step.
    # That step runs silently (it would print a manifest whose hashes predate
    # its own output) and is recorded by the next collect_evidence run.
    for cache in ROOT.rglob("__pycache__"):
        shutil.rmtree(cache, ignore_errors=True)
    final = subprocess.run(
        [sys.executable, "-X", "utf8", "scripts/fetch_and_verify.py", "--write-manifest"],
        cwd=str(ROOT), capture_output=True, text=True, encoding="utf-8",
        errors="replace",
        timeout=900,
    )
    print(f"{'final_manifest':28s} exit={final.returncode}  lines={final.stdout.count(chr(10))}")
    for cache in ROOT.rglob("__pycache__"):
        shutil.rmtree(cache, ignore_errors=True)
    if final.returncode != 0:
        codes.append(final.returncode)
    return 0 if all(c == 0 for c in codes) else 1


if __name__ == "__main__":
    raise SystemExit(main())
