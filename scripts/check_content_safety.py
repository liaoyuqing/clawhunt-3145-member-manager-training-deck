"""Scan every deliverable for secrets, local paths, IPs and real organisations.

Covers the PPTX (all slide text and speaker notes), the exported PDF, the
wireframe source and every text file in the repository.

The forbidden strings live in scripts/_blocklist.py. That module is the
blocklist itself, so its tables would match every ordinary pattern; the skip is
therefore layered instead of file-wide:

* word patterns (IPs, drive letters, identity, client labels, key prefixes) are
  skipped for _blocklist.py, otherwise it would match its own tables;
* credential patterns (platform key, GitHub token, api-key prefix, credential
  header, private key header) are applied to every file including _blocklist.py;
* real organisation and person names are applied to _blocklist.py outside its
  own data tables, which are masked first.

Generated render artifacts under preview/ (gitignored, never published) are not
scanned: they are smokes of our own wireframe, not deliverables.

Usage:  python scripts/check_content_safety.py [--root DIR] [--extra PATH ...]
Final line:
  RESULT: PASS files=NN hits=0 word_skip=1 credential_scan=all
"""

from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "scripts"))

import _blocklist as B  # noqa: E402

SKIP_DIRS = {".git", "__pycache__", ".lo-profile", ".pytest_cache", ".mypy_cache", "preview"}
TEXT_SUFFIXES = {".md", ".txt", ".py", ".json", ".svg", ".yml", ".yaml", ".toml",
                 ".cfg", ".ini", ".csv", ".html", ".css", ".js", ".ts", ".mjs"}
BINARY_SUFFIXES = {".png", ".jpg", ".jpeg", ".gif", ".zip", ".ico"}

ALL_PATTERNS = [(name, re.compile(src, B.PATTERN_FLAGS)) for name, src in B.PATTERN_SPECS]
CRED_NAMES = set(B.CREDENTIAL_PATTERNS)
WORD_PATTERNS = [(n, rx) for n, rx in ALL_PATTERNS if n not in CRED_NAMES]
CRED_PATTERNS = [(n, rx) for n, rx in ALL_PATTERNS if n in CRED_NAMES]
REAL_RE = re.compile("|".join(re.escape(e) for e in B.REAL_ENTITIES))

# The two data tables of the blocklist module, masked before the real-entity scan
# so that the module does not report the vocabulary it is built to contain.
DATA_BLOCK_RE = re.compile(r"^(?:PATTERN_SPECS|REAL_ENTITIES)\s*=\s*\[.*?^\]", re.S | re.M)


def iter_files(root: Path):
    for p in sorted(root.rglob("*")):
        if not p.is_file():
            continue
        if any(part in SKIP_DIRS for part in p.parts):
            continue
        yield p


def extract_pptx(path: Path) -> list[tuple[str, str]]:
    from pptx import Presentation

    chunks = []
    prs = Presentation(str(path))
    for idx, slide in enumerate(prs.slides, start=1):
        parts = []
        for shape in slide.shapes:
            if shape.has_text_frame and shape.text_frame.text.strip():
                parts.append(shape.text_frame.text)
            elif getattr(shape, "has_table", False) and shape.has_table:
                for row in shape.table.rows:
                    for cell in row.cells:
                        if cell.text.strip():
                            parts.append(cell.text)
        if slide.has_notes_slide:
            notes = slide.notes_slide.notes_text_frame.text.strip()
            if notes:
                parts.append(notes)
        chunks.append((f"slide {idx}", "\n".join(parts)))
    return chunks


def extract_pdf(path: Path) -> list[tuple[str, str]]:
    import fitz

    doc = fitz.open(str(path))
    return [(f"page {i + 1}", doc[i].get_text()) for i in range(doc.page_count)]


def text_chunks(path: Path) -> list[tuple[str, str, bool]]:
    """Return [(label, text, cred_only)] for one file; empty for binaries.

    cred_only marks chunks that are raw binary decoded as text: only credential
    shapes are meaningful there, prose patterns would match random bytes.
    """
    suffix = path.suffix.lower()
    if suffix == ".pptx":
        return [(label, text, False) for label, text in extract_pptx(path)]
    if suffix == ".pdf":
        chunks = [(label, text, False) for label, text in extract_pdf(path)]
        chunks.append((f"{path.name}#raw-bytes", path.read_bytes().decode("latin-1"), True))
        return chunks
    if suffix not in BINARY_SUFFIXES and suffix in TEXT_SUFFIXES:
        return [(path.name, path.read_text(encoding="utf-8", errors="ignore"), False)]
    return []


def scan_lines(label: str, text: str, hits: list, patterns) -> None:
    for lineno, line in enumerate(text.splitlines(), start=1):
        for name, rx in patterns:
            for m in rx.finditer(line):
                hits.append((label, lineno, name, m.group(0)[:60], line.strip()[:120]))


def scan_entities(label: str, text: str, hits: list) -> None:
    for lineno, line in enumerate(text.splitlines(), start=1):
        for m in REAL_RE.finditer(line):
            hits.append((label, lineno, "real_entity", m.group(0), line.strip()[:120]))


def mask_blocklist_tables(text: str) -> str:
    return DATA_BLOCK_RE.sub("", text)


def scan_file(path: Path, hits: list, lenient: bool) -> None:
    for label, text, cred_only in text_chunks(path):
        if cred_only:
            scan_lines(label, text, hits, CRED_PATTERNS)
        elif lenient:
            # word tables skipped, credential patterns still applied to the file,
            # real entities applied to everything except the blocklist tables
            scan_lines(label, text, hits, CRED_PATTERNS)
            scan_entities(label, mask_blocklist_tables(text), hits)
        else:
            scan_lines(label, text, hits, ALL_PATTERNS)
            scan_entities(label, text, hits)


def main(argv=None) -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--root", default=str(ROOT))
    ap.add_argument("--extra", nargs="*", default=[])
    args = ap.parse_args(argv)

    root = Path(args.root).resolve()
    hits: list = []
    scanned = 0
    word_skip = 0
    per_file: list[tuple[str, int]] = []

    for path in iter_files(root):
        scanned += 1
        lenient = path.name in B.SELF_EXCLUDE
        if lenient:
            word_skip += 1
        before = len(hits)
        try:
            scan_file(path, hits, lenient)
        except Exception as exc:  # unreadable file is a finding, not a crash
            hits.append((path.name, 0, "unreadable", repr(exc)[:60], ""))
        per_file.append((path.relative_to(root).as_posix(), len(hits) - before))

    for extra in args.extra:
        p = Path(extra)
        if not p.exists():
            continue
        scanned += 1
        before = len(hits)
        scan_lines(f"extra:{p.name}", p.read_text(encoding="utf-8", errors="ignore"),
                   hits, ALL_PATTERNS)
        scan_entities(f"extra:{p.name}", p.read_text(encoding="utf-8", errors="ignore"), hits)
        per_file.append((f"extra:{p.name}", len(hits) - before))

    for rel, n in per_file:
        if n:
            print(f"HIT   {rel}: {n}")
    for label, lineno, name, value, line in hits[:40]:
        print(f"      {label}:{lineno} [{name}] {value!r} :: {line}")

    counters = f"word_skip={word_skip} credential_scan=all"
    print(f"files={scanned} hits={len(hits)} {counters}")
    if hits:
        print(f"RESULT: FAIL files={scanned} hits={len(hits)} {counters}")
        return 1
    print(f"RESULT: PASS files={scanned} hits=0 {counters}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
