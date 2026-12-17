"""The three self-check scripts must keep their documented contract."""

from __future__ import annotations

from _helpers import run_script


def test_check_deck_line():
    res = run_script("check_deck.py")
    assert res.returncode == 0, res.stdout + res.stderr
    lines = res.stdout.strip().splitlines()
    result = [ln for ln in lines if ln.startswith("RESULT: ")]
    assert len(result) == 1
    assert result[0].startswith("RESULT: PASS pages=")
    assert "chapters=10" in result[0] and "toc_ok=1" in result[0]
    assert "notes_nonempty=" in result[0] and "examples=4" in result[0]
    assert "l1l2_table=1" in result[0]
    assert "total_minutes=120" in result[0] and "winback=1" in result[0]


def test_check_deck_prints_renderer_contract():
    res = run_script("check_deck.py")
    lines = res.stdout.strip().splitlines()
    assert lines[-1].startswith("RENDERER_CONTRACT png=")
    assert "png=3200x2000" in lines[-1] and "svg=1600x1000" in lines[-1]


def test_check_content_safety_clean():
    res = run_script("check_content_safety.py")
    assert res.returncode == 0, res.stdout + res.stderr
    assert res.stdout.strip().splitlines()[-1].startswith("RESULT: PASS files=")
    assert "hits=0" in res.stdout


def test_blocklist_is_scanned_with_a_narrower_skip():
    res = run_script("check_content_safety.py")
    last = res.stdout.strip().splitlines()[-1]
    assert "word_skip=1" in last and "credential_scan=all" in last


def test_check_fiction_clean():
    res = run_script("check_fiction.py")
    assert res.returncode == 0, res.stdout + res.stderr
    assert res.stdout.strip().splitlines()[-1] == "RESULT: PASS names=14 outside_whitelist=0"
