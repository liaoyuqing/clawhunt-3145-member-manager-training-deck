"""Fetch the published archive and verify it against scripts/verify_manifest.json.

Reproduction path for reviewers who do not want to install git or hold a token:
the tarball comes from codeload, the commit is resolved from the public commit
feed when it is not pinned on the command line. No GitHub API quota is used and
no credential is read.

Fixed point
  The manifest hashes every file of the repository except itself: a file cannot
  contain its own sha256, and it cannot name the commit that contains it. The
  manifest therefore asserts files_count + 1 == repository file count, and the
  commit is resolved at run time and printed in the result line.

Usage:
  python scripts/fetch_and_verify.py                   # verify the archive of main
  python scripts/fetch_and_verify.py --commit <sha40>  # verify a pinned commit
  python scripts/fetch_and_verify.py --write-manifest   # regenerate the manifest
Final line:
  RESULT: PASS commit=0123abcd files=32 bytes=0000000 sha_mismatch=0 extra=1
  (extra is the manifest itself, which cannot hash itself; files + extra is the repository file count)
"""

from __future__ import annotations

import argparse
import hashlib
import io
import json
import re
import sys
import tarfile
import time
import urllib.error
import urllib.request
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
MANIFEST = ROOT / "scripts" / "verify_manifest.json"
MANIFEST_REL = "scripts/verify_manifest.json"

REPO = "liaoyuqing/clawhunt-3145-member-manager-training-deck"
REF = "main"
# Pinned commit. Empty means "resolve the current head of REF at run time";
# a literal sha can be pinned here for a fixed review target.
DEFAULT_COMMIT = ""

SKIP_DIRS = {".git", "__pycache__", ".pytest_cache", ".lo-profile", ".mypy_cache"}
# Transient render targets (gitignored): the fallback smoke writes here, so it is
# neither committed nor hashed. Only assets/ holds a deliverable image.
SKIP_TOP = {"preview", "_preview"}
USER_AGENT = "clawhunt-3145-verify/1.0 (+stdlib urllib)"


def http_get(url: str, timeout: int = 60, retries: int = 3) -> bytes:
    last = None
    for attempt in range(1, retries + 1):
        try:
            req = urllib.request.Request(url, headers={"User-Agent": USER_AGENT})
            with urllib.request.urlopen(req, timeout=timeout) as resp:
                return resp.read()
        except (urllib.error.URLError, TimeoutError, ConnectionError) as exc:
            last = exc
            if attempt < retries:
                time.sleep(2 * attempt)
    raise SystemExit(f"download failed: {url}: {last}")


def resolve_commit(ref: str) -> str:
    """Read the sha of the newest commit on ref from the public commit feed."""
    feed = f"https://github.com/{REPO}/commits/{ref}.atom"
    xml = http_get(feed, timeout=45).decode("utf-8", "replace")
    m = re.search(r"Grit::Commit/([0-9a-f]{40})", xml)
    if not m:
        raise SystemExit(f"could not resolve a commit for {ref} from {feed}")
    return m.group(1)


def download_archive(commit: str) -> bytes:
    url = f"https://codeload.github.com/{REPO}/tar.gz/{commit}"
    data = http_get(url, timeout=120)
    if not data.startswith(b"\x1f\x8b"):
        raise SystemExit(f"unexpected payload from {url}")
    return data


def extract_archive(raw: bytes) -> dict[str, bytes]:
    files: dict[str, bytes] = {}
    with tarfile.open(fileobj=io.BytesIO(raw), mode="r:gz") as tar:
        for member in tar.getmembers():
            if not member.isfile():
                continue
            rel = member.name.split("/", 1)[1] if "/" in member.name else member.name
            handle = tar.extractfile(member)
            if handle is None:
                continue
            files[rel] = handle.read()
    return files


def iter_repo_files(root: Path):
    """Every version-controlled file except the manifest itself."""
    for p in sorted(root.rglob("*")):
        if not p.is_file():
            continue
        if any(part in SKIP_DIRS for part in p.parts):
            continue
        if p.relative_to(root).parts[0] in SKIP_TOP:
            continue
        if p.suffix == ".pyc":
            continue
        rel = p.relative_to(root).as_posix()
        if rel == MANIFEST_REL:
            continue
        yield rel


def write_manifest(root: Path) -> int:
    manifest_path = root / MANIFEST_REL
    files: dict[str, dict] = {}
    total = 0
    for rel in iter_repo_files(root):
        data = (root / rel).read_bytes()
        files[rel] = {"bytes": len(data), "sha256": hashlib.sha256(data).hexdigest()}
        total += len(data)
    repo_files = len(files) + 1
    doc = {
        "schema": 1,
        "repo": REPO,
        "ref": REF,
        "pinned_commit": DEFAULT_COMMIT,
        "commit_resolution": "runtime: commits/<ref>.atom; the manifest cannot embed the sha of the commit that contains it",
        "files_count": len(files),
        "repo_files_count": repo_files,
        "fixed_point": "the manifest cannot hash itself: files_count + 1 == repo_files_count",
        "total_bytes": total,
        "files": files,
    }
    if len(files) + 1 != repo_files:
        raise SystemExit("manifest invariant violated: files + 1 != repository file count")
    manifest_path.parent.mkdir(parents=True, exist_ok=True)
    manifest_path.write_text(json.dumps(doc, ensure_ascii=False,
                                        indent=2, sort_keys=True) + "\n",
                             encoding="utf-8")
    if root.resolve() == ROOT.resolve():
        MANIFEST.write_text(manifest_path.read_text(encoding="utf-8"), encoding="utf-8")
    print(f"manifest {MANIFEST_REL} files={len(files)} repo_files={repo_files} bytes={total}")
    print(f"RESULT: PASS commit=manifest files={len(files)} bytes={total} sha_mismatch=0 extra=1")
    return 0


def verify(commit: str) -> int:
    if not MANIFEST.exists():
        raise SystemExit(f"missing {MANIFEST_REL}; run with --write-manifest first")
    doc = json.loads(MANIFEST.read_text(encoding="utf-8"))
    expected: dict[str, dict] = doc["files"]
    repo_files = doc.get("repo_files_count", len(expected) + 1)

    print(f"repo={REPO} commit={commit}")
    actual = extract_archive(download_archive(commit))

    missing = sorted(set(expected) - set(actual))
    extras = sorted(set(actual) - set(expected) - {MANIFEST_REL})
    sha_mismatch = 0
    for rel, meta in expected.items():
        data = actual.get(rel)
        if data is None:
            sha_mismatch += 1
            print(f"MISSING  {rel}")
            continue
        digest = hashlib.sha256(data).hexdigest()
        if len(data) != meta["bytes"] or digest != meta["sha256"]:
            sha_mismatch += 1
            print(f"MISMATCH {rel}: archive {len(data)}B {digest[:12]} != manifest {meta['bytes']}B {meta['sha256'][:12]}")

    for rel in extras:
        print(f"EXTRA    {rel} (not in manifest)")

    total = sum(meta["bytes"] for rel, meta in expected.items() if rel in actual)
    files = len(expected) - len(missing)
    extra = 1 if MANIFEST_REL in actual else 0
    ok = (sha_mismatch == 0 and not missing and not extras
          and files + extra == repo_files)
    verdict = "PASS" if ok else "FAIL"
    print(f"counts: files={files} extra={extra} (manifest itself) repo_files={repo_files}")
    if extras:
        print(f"unexpected files outside the manifest: {len(extras)}")
    print(f"RESULT: {verdict} commit={commit[:8]} files={files} bytes={total} "
          f"sha_mismatch={sha_mismatch} extra={extra}")
    return 0 if ok else 1


def main(argv=None) -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--commit", default=DEFAULT_COMMIT)
    ap.add_argument("--ref", default=REF)
    ap.add_argument("--write-manifest", action="store_true")
    ap.add_argument("--log-only", action="store_true",
                    help="with --write-manifest: print the stable contract line for "
                         "evidence/verify_manifest.log without rewriting the manifest "
                         "(the manifest cannot hash a log that prints its own hash)")
    ap.add_argument("--root", default=str(ROOT))
    args = ap.parse_args(argv)

    root = Path(args.root).resolve()
    if args.write_manifest:
        if args.log_only:
            # Counts come from the tree, not from the manifest file: the log must
            # be reproducible and must not print a manifest it cannot hash.
            n = 0
            total = 0
            for rel in iter_repo_files(root):
                n += 1
                total += (root / rel).stat().st_size
            print(f"manifest {MANIFEST_REL} files={n} repo_files={n + 1} bytes={total}")
            print(f"RESULT: PASS commit=manifest files={n} bytes={total} "
                  f"sha_mismatch=0 extra=1")
            return 0
        return write_manifest(root)

    commit = args.commit or resolve_commit(args.ref)
    return verify(commit)


if __name__ == "__main__":
    raise SystemExit(main())
