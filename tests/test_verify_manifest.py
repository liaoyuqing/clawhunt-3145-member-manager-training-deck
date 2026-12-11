"""The manifest must cover every version-controlled file and match disk exactly."""

from __future__ import annotations

import hashlib
import json

from _helpers import ROOT

import fetch_and_verify as F

MANIFEST = ROOT / "scripts" / "verify_manifest.json"
MANIFEST_REL = "scripts/verify_manifest.json"
SKIP_DIRS = {".git", "__pycache__", ".pytest_cache", ".lo-profile", ".mypy_cache"}


def repo_files() -> list[str]:
    out = []
    for p in sorted(ROOT.rglob("*")):
        if not p.is_file():
            continue
        if any(part in SKIP_DIRS for part in p.parts):
            continue
        if p.relative_to(ROOT).parts[0] in F.SKIP_TOP:
            continue
        if p.suffix == ".pyc":
            continue
        out.append(p.relative_to(ROOT).as_posix())
    return out


def manifest() -> dict:
    return json.loads(MANIFEST.read_text(encoding="utf-8"))


def test_manifest_exists_and_has_schema():
    doc = manifest()
    assert doc["schema"] == 1
    assert doc["repo"].endswith("clawhunt-3145-member-manager-training-deck")
    assert doc["ref"] == "main"
    assert doc["files_count"] == len(doc["files"])
    assert "fixed_point" in doc


def test_manifest_covers_every_file():
    """Files + the manifest itself == every version-controlled file."""
    all_files = repo_files()
    assert MANIFEST_REL in all_files
    assert set(manifest()["files"]) | {MANIFEST_REL} == set(all_files)


def test_manifest_entries_plus_one_equal_repo_file_count():
    doc = manifest()
    assert len(doc["files"]) + 1 == len(repo_files())
    assert doc["repo_files_count"] == len(repo_files())


def test_manifest_covers_evidence_logs():
    covered = set(manifest()["files"])
    logs = {f for f in repo_files() if f.startswith("evidence/") and f.endswith(".log")}
    assert logs, "evidence logs must be part of the repository"
    assert logs <= covered


def test_manifest_hashes_match_disk():
    for rel, meta in manifest()["files"].items():
        data = (ROOT / rel).read_bytes()
        assert meta["bytes"] == len(data), rel
        assert meta["sha256"] == hashlib.sha256(data).hexdigest(), rel


def test_manifest_total_bytes():
    doc = manifest()
    assert doc["total_bytes"] == sum(m["bytes"] for m in doc["files"].values())


def test_manifest_does_not_list_itself():
    assert MANIFEST_REL not in manifest()["files"]


def test_manifest_writer_invariant_on_scratch_tree(tmp_path):
    root = tmp_path / "repo"
    (root / "scripts").mkdir(parents=True)
    (root / "a.txt").write_text("one", encoding="utf-8")
    (root / "scripts" / "b.py").write_text("print(1)", encoding="utf-8")
    F.write_manifest(root)
    doc = json.loads((root / MANIFEST_REL).read_text(encoding="utf-8"))
    assert doc["files_count"] == 2
    assert doc["repo_files_count"] == 3
    assert doc["files_count"] + 1 == doc["repo_files_count"]
    assert MANIFEST_REL not in doc["files"]
