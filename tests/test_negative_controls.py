"""Negative controls: the scanners must actually catch what they claim to catch.

A green scanner that cannot fail proves nothing, so each check is re-run against
a deliberately dirty input and must report the hit.

The dirty samples are assembled from fragments at runtime so that this test file
does not itself trip the repository-wide safety scan.
"""

from __future__ import annotations

import pytest

from _helpers import run_script


def j(*parts: str) -> str:
    return "".join(parts)


DIRTY = [
    (j("token cph", "_0123456789abcdef"), "platform_api_key"),
    (j("header Authorization", ": Bearer ", "abcdefgh1234"), "auth_header"),
    (j("call 127", ".0.0.1:8080 now"), "loopback_host"),
    (j("open C", ":/data/deck.pptx"), "local_drive_path"),
    (j("owner Nine", "fold"), "identity_name"),
    (j("客户名", "称：某集团"), "client_name_label"),
    (j("企业 ", "华为", "技术有限公司"), "real_entity"),
]


@pytest.mark.parametrize("payload, expected", DIRTY)
def test_safety_scanner_detects(tmp_path, payload, expected):
    dirty = tmp_path / "dirty.txt"
    dirty.write_text(payload, encoding="utf-8")
    res = run_script("check_content_safety.py", "--root", str(tmp_path), "--extra", str(dirty))
    assert "RESULT: FAIL" in res.stdout, res.stdout + res.stderr
    assert expected in res.stdout
    assert res.returncode == 1


def test_safety_scanner_clean_dir(tmp_path):
    clean = tmp_path / "clean.txt"
    clean.write_text("会员经理培训课件，案例均为虚构。", encoding="utf-8")
    res = run_script("check_content_safety.py", "--root", str(tmp_path))
    assert "RESULT: PASS files=1 hits=0 word_skip=0 credential_scan=all" in res.stdout


def test_blocklist_word_skip_is_not_credential_skip(tmp_path):
    """Skipping the blocklist's word tables must not skip credential scanning."""
    from _helpers import ROOT

    scripts = tmp_path / "scripts"
    scripts.mkdir()
    source = (ROOT / "scripts" / "_blocklist.py").read_text(encoding="utf-8")
    token = j("ghp", "_", "abcdefghijklmnopqrstuvwx")
    (scripts / "_blocklist.py").write_text(source + "\n# " + token + "\n", encoding="utf-8")

    res = run_script("check_content_safety.py", "--root", str(tmp_path))
    assert "RESULT: FAIL" in res.stdout, res.stdout + res.stderr
    assert "github_token" in res.stdout
    assert "word_skip=1" in res.stdout
    assert res.returncode == 1


FICTION_DIRTY = [
    j("企业名称：", "华为", "技术有限公司"),
    j("会员经理王大", "力负责这家会员"),
    j("联系 ", "腾讯", "控股 的采购"),
    j("供应商是某精工", "集团"),
]


@pytest.mark.parametrize("text", FICTION_DIRTY)
def test_fiction_scanner_detects(tmp_path, text):
    sample = tmp_path / "sample.txt"
    sample.write_text(text, encoding="utf-8")
    res = run_script("check_fiction.py", "--text-file", str(sample))
    assert "RESULT: FAIL" in res.stdout, res.stdout + res.stderr
    assert res.returncode == 1


def test_fiction_scanner_accepts_roster(tmp_path):
    sample = tmp_path / "ok.txt"
    sample.write_text("会员经理陈亦然跟进澜屿精工，复核人顾清和。", encoding="utf-8")
    res = run_script("check_fiction.py", "--text-file", str(sample))
    assert "RESULT: PASS" in res.stdout, res.stdout + res.stderr
