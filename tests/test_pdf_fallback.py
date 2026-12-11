"""The offline PDF fallback must reproduce the deck without LibreOffice.

The deliverable PDF is the LibreOffice export pinned in verify_manifest.json.
This test covers the other path: a machine with no soffice at all must still be
able to produce a PDF with the same 33 pages and the same copy.
"""

from __future__ import annotations

import os
import re
import subprocess
import sys

import pytest

from _helpers import ROOT

import deck_content as C


def _run_fallback(out_path, extra_env=None):
    env = dict(os.environ)
    env.pop("SOFFICE", None)
    # An empty bin dir as the whole PATH: shutil.which("soffice") finds nothing.
    empty = out_path.parent / "empty-bin"
    empty.mkdir(exist_ok=True)
    env["PATH"] = str(empty)
    if extra_env:
        env.update(extra_env)
    return subprocess.run(
        [sys.executable, "-X", "utf8", str(ROOT / "scripts" / "export_pdf_fallback.py"),
         "--out", str(out_path)],
        cwd=str(ROOT), env=env, capture_output=True, text=True, encoding="utf-8",
        timeout=300,
    )


def _norm(text):
    return re.sub(r"\s+", "", text).replace("\u30fb", "\u00b7")


def test_fallback_without_soffice(tmp_path):
    out = tmp_path / "fallback.pdf"
    res = _run_fallback(out)
    assert res.returncode == 0, res.stdout + res.stderr
    lines = res.stdout.strip().splitlines()
    assert lines[-1] == "RESULT: PASS pages=33 pdf_pages=33", lines[-1]
    assert "EXTERNAL_PROCESSES 0" in res.stdout

    import fitz

    doc = fitz.open(str(out))
    assert doc.page_count == 33 == len(C.SLIDES)
    missing = []
    for index, slide in enumerate(C.SLIDES):
        title = _norm(slide["title"])
        if title not in _norm(doc[index].get_text()):
            missing.append((index + 1, slide["title"]))
    assert not missing, missing


def test_fallback_refuses_to_overwrite_the_deliverable(tmp_path):
    deliverable = ROOT / "deck" / "member-manager-training-deck.pdf"
    before = deliverable.stat().st_mtime_ns
    res = _run_fallback(deliverable)
    assert res.returncode == 2
    assert res.stdout.strip().splitlines()[-1].startswith("RESULT: FAIL")
    assert deliverable.stat().st_mtime_ns == before


def test_soffice_is_still_the_default_backend(monkeypatch):
    import build_deck

    monkeypatch.delenv("SOFFICE", raising=False)
    fake = "/opt/libreoffice/program/soffice"
    monkeypatch.setattr(build_deck.shutil, "which",
                        lambda name: fake if "soffice" in name else None)
    assert build_deck.find_soffice() == fake

    # Without soffice the build must fail with an actionable pointer to the
    # fallback, not silently switch the deliverable to the approximate renderer.
    monkeypatch.setattr(build_deck, "find_soffice", lambda: None)
    with pytest.raises(SystemExit) as excinfo:
        build_deck.convert_pdf()
    assert "export_pdf_fallback.py" in str(excinfo.value)
