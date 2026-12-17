"""Validate the built deck against the acceptance criteria of order #3145.

Checks
  1. slide count within 30-35
  2. all ten chapters have pages
  3. agenda page numbers equal the real first page of each chapter
  4. capability card and requirement card each have one good and one bad example
  5. an L1 vs L2 permission comparison table exists and states that L1 may not
     send match scripts to a member while L2 may
  6. every slide carries non-empty speaker notes
  7. the exported PDF has the same page count as the deck
  8. every speaker note starts with "讲授时长：N 分钟｜" and the per-slide
     minutes add up to 120 (tolerance 5 minutes, Q&A included)
  9. the cover and the agenda both state the total pages and total minutes
 10. chapter 7 has a dedicated win-back page (降级 / 暂停 / 不续约 with the
     3 / 7 / 14 day deadlines) beside the renewal timeline and value review

Usage:  python scripts/check_deck.py [--pptx P] [--pdf P]
Final line:
  RESULT: PASS pages=NN chapters=10 toc_ok=1 notes_nonempty=NN/NN examples=4 l1l2_table=1 total_minutes=120 winback=1
"""

from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

from pptx import Presentation

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "scripts"))

import deck_content as C  # noqa: E402

DEFAULT_PPTX = ROOT / "deck" / "member-manager-training-deck.pptx"
DEFAULT_PDF = ROOT / "deck" / "member-manager-training-deck.pdf"
PAGE_MIN, PAGE_MAX = 30, 35

EXAMPLE_TITLES = ["能力卡 · 好例", "能力卡 · 坏例", "需求卡 · 好例", "需求卡 · 坏例"]
NOTE_MINUTES_RE = re.compile(r"^讲授时长：(\d+)\s*分钟[｜|]")
WINBACK_NEEDLES = ("降级", "暂停", "不续约", "D0",
                   "3 日内首联", "7 日内方案", "14 日内结案")


def slide_texts(slide):
    """All visible text of a slide (tables flattened, notes excluded)."""
    out = []
    for shape in slide.shapes:
        if shape.has_text_frame:
            t = shape.text_frame.text.strip()
            if t:
                out.append(t)
        elif getattr(shape, "has_table", False) and shape.has_table:
            for row in shape.table.rows:
                for cell in row.cells:
                    t = cell.text.strip()
                    if t:
                        out.append(t)
    return out


def chapter_of(slide):
    """Chapter number parsed from the footer marker, e.g. '§3  ...'."""
    for shape in slide.shapes:
        if not shape.has_text_frame:
            continue
        m = re.match(r"^§(\d{1,2})\b", shape.text_frame.text.strip())
        if m:
            return int(m.group(1))
    return None


def toc_rows(slide):
    """Parse (no, title, page) rows from the agenda slide by geometry."""
    items = []
    for shape in slide.shapes:
        if not shape.has_text_frame:
            continue
        txt = shape.text_frame.text.strip()
        if not txt or txt in ("课程目录", "目录与页码"):
            continue
        top = shape.top / 914400
        if not (2.3 < top < 6.25):
            continue
        items.append((round(top, 2), shape.left / 914400, txt))

    rows = {}
    for top, left, txt in items:
        key = (round(top * 2) / 2, 0 if left < 6.0 else 1)
        rows.setdefault(key, []).append((left, txt))

    parsed = []
    for key in sorted(rows):
        cells = [t for _, t in sorted(rows[key])]
        if len(cells) != 3:
            continue
        no_s, title, page_s = cells
        if not re.fullmatch(r"\d{1,2}", no_s) or not re.fullmatch(r"\d{1,2}", page_s):
            continue
        parsed.append((int(no_s), title, int(page_s)))
    return parsed


def l1l2_table(prs):
    """Return (page_no, table) for the L1/L2 comparison table, if any."""
    for idx, slide in enumerate(prs.slides, start=1):
        for shape in slide.shapes:
            if not (getattr(shape, "has_table", False) and shape.has_table):
                continue
            table = shape.table
            header = [cell.text.strip() for cell in table.rows[0].cells]
            joined = " ".join(header)
            if "L1" in joined and "L2" in joined:
                return idx, table
    return None, None


def check(pptx_path: Path, pdf_path: Path | None):
    problems = []
    prs = Presentation(str(pptx_path))
    slides = list(prs.slides)
    pages = len(slides)

    if not (PAGE_MIN <= pages <= PAGE_MAX):
        problems.append(f"page count {pages} outside {PAGE_MIN}-{PAGE_MAX}")

    first_page = {}
    for idx, slide in enumerate(slides, start=1):
        ch = chapter_of(slide)
        if ch and ch not in first_page:
            first_page[ch] = idx
    missing = [c["no"] for c in C.CHAPTERS if c["no"] not in first_page]
    if missing:
        problems.append(f"chapters missing pages: {missing}")
    chapters_found = len(first_page)

    toc_ok = 1
    toc_slide = None
    for s in slides:
        if any("目录与页码" in t for t in slide_texts(s)):
            toc_slide = s
            break
    if toc_slide is None:
        problems.append("agenda slide not found")
        toc_ok = 0
    else:
        rows = toc_rows(toc_slide)
        expected = {c["no"]: (c["title"], first_page.get(c["no"])) for c in C.CHAPTERS}
        if len(rows) != len(C.CHAPTERS):
            problems.append(f"agenda rows parsed={len(rows)} expected={len(C.CHAPTERS)}")
            toc_ok = 0
        for no, title, page in rows:
            if no not in expected:
                problems.append(f"agenda unknown chapter {no}")
                toc_ok = 0
                continue
            exp_title, exp_page = expected[no]
            if title != exp_title or page != exp_page:
                problems.append(
                    f"agenda mismatch ch{no}: toc=({title!r},{page}) real=({exp_title!r},{exp_page})"
                )
                toc_ok = 0
        if toc_ok:
            print(f"TOC   {[(n, p) for n, _, p in rows]} == actual {first_page}")

    marks = {}
    for idx, slide in enumerate(slides, start=1):
        texts = set(slide_texts(slide))
        for title in EXAMPLE_TITLES:
            if title in texts:
                marks.setdefault(title, []).append(idx)
    for title in EXAMPLE_TITLES:
        if len(marks.get(title, [])) != 1:
            problems.append(f"example page {title!r} found {marks.get(title, [])}")
    examples = sum(len(v) for v in marks.values())

    l1l2_ok = 0
    page, table = l1l2_table(prs)
    if table is None:
        problems.append("L1/L2 comparison table not found")
    else:
        header = [cell.text.strip() for cell in table.rows[0].cells]
        rows = [[c.text.strip() for c in r.cells] for r in list(table.rows)[1:]]
        match = [r for r in rows if "对接话术" in r[0]]
        if not match:
            problems.append("L1/L2 table lacks the 对接话术 row")
        else:
            row = match[0]
            l1_cell, l2_cell = row[1], row[2]
            l1_denied = "不可以" in l1_cell or "不得" in l1_cell
            l2_allowed = "可以" in l2_cell and "不可以" not in l2_cell
            if not (l1_denied and l2_allowed):
                problems.append(f"L1/L2 send row wrong: {row}")
            else:
                l1l2_ok = 1
                print(f"L1L2  page={page} header={header} send_row={row}")
        if len(rows) < 6:
            problems.append(f"L1/L2 table only {len(rows)} rows")

    notes_nonempty = 0
    minutes = []
    for idx, slide in enumerate(slides, start=1):
        text = (slide.notes_slide.notes_text_frame.text.strip()
                if slide.has_notes_slide else "")
        if text:
            notes_nonempty += 1
        else:
            problems.append(f"slide {idx} has empty notes")
            minutes.append(0)
            continue
        m = NOTE_MINUTES_RE.match(text)
        if not m or int(m.group(1)) <= 0:
            problems.append(f"slide {idx} notes lack the 讲授时长：N 分钟 prefix")
            minutes.append(0)
        else:
            minutes.append(int(m.group(1)))
    total_minutes = sum(minutes)
    if abs(total_minutes - C.TARGET_MINUTES) > C.MINUTES_TOLERANCE:
        problems.append(
            f"notes total {total_minutes} min is not ~{C.TARGET_MINUTES} "
            f"(±{C.MINUTES_TOLERANCE})"
        )
    if pages == len(C.SLIDES) and minutes != [int(s["minutes"]) for s in C.SLIDES]:
        problems.append("per-slide notes minutes drifted from SLIDES[*]['minutes']")
    # A slide title that names its own duration must agree with the notes.
    for idx, slide in enumerate(slides, start=1):
        title_text = " ".join(
            sh.text_frame.text.strip() for sh in slide.shapes
            if sh.has_text_frame and 0.9 < sh.top / 914400 < 1.85
        )
        for claimed in re.findall(r"（(\d+) 分钟）", title_text):
            if idx <= len(minutes) and int(claimed) != minutes[idx - 1]:
                problems.append(
                    f"slide {idx} title claims {claimed} 分钟 but notes say {minutes[idx - 1]} 分钟")

    if pdf_path is None or not pdf_path.exists():
        problems.append(f"PDF missing: {pdf_path}")
    else:
        import fitz

        doc = fitz.open(str(pdf_path))
        if doc.page_count != pages:
            problems.append(f"PDF pages {doc.page_count} != deck pages {pages}")

    cover_text = " ".join(slide_texts(slides[0])) if slides else ""
    if f"{total_minutes} 分钟" not in cover_text or f"全课 {pages} 页" not in cover_text:
        problems.append("cover does not state the total minutes and page count")
    if toc_slide is not None:
        toc_text = " ".join(slide_texts(toc_slide))
        if f"合计 {total_minutes} 分钟" not in toc_text or f"全课 {pages} 页" not in toc_text:
            problems.append("agenda does not state the total minutes and page count")

    ch7 = [i for i, s in enumerate(slides, start=1) if chapter_of(s) == 7]
    winback_page = None
    for idx in ch7:
        text = " ".join(slide_texts(slides[idx - 1]))
        if "挽回" in text and all(n in text for n in WINBACK_NEEDLES):
            winback_page = idx
            break
    winback_ok = 1 if winback_page else 0
    if not winback_ok:
        problems.append("chapter 7 lacks a win-back page (降级/暂停/不续约 + 3/7/14 日时限)")
    if len(ch7) < 3:
        problems.append(f"chapter 7 only has {len(ch7)} pages (timeline, review, win-back expected)")
    print(f"TIME  per_slide={minutes} total={total_minutes} "
          f"target={C.TARGET_MINUTES}±{C.MINUTES_TOLERANCE}")
    print(f"WINBACK page={winback_page} chapter7_pages={ch7}")

    stats = {
        "pages": pages,
        "chapters": chapters_found,
        "toc_ok": toc_ok,
        "notes_nonempty": notes_nonempty,
        "examples": examples,
        "l1l2_table": l1l2_ok,
        "total_minutes": total_minutes,
        "winback": winback_ok,
    }
    return (not problems), stats, problems


def main(argv=None) -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--pptx", default=str(DEFAULT_PPTX))
    ap.add_argument("--pdf", default=str(DEFAULT_PDF))
    args = ap.parse_args(argv)

    pptx_path = Path(args.pptx)
    pdf_path = Path(args.pdf) if args.pdf else None
    if not pptx_path.exists():
        print(f"RESULT: FAIL missing deck {pptx_path}")
        return 2

    ok, stats, problems = check(pptx_path, pdf_path)
    print(f"deck  {pptx_path}")
    for p in problems:
        print(f"FAIL  {p}")
    if ok:
        print(
            "RESULT: PASS pages={pages} chapters={chapters} toc_ok={toc_ok} "
            "notes_nonempty={notes_nonempty}/{pages} examples={examples} "
            "l1l2_table={l1l2_table} total_minutes={total_minutes} "
            "winback={winback}".format(**stats)
        )
        print(renderer_contract_line())
        return 0

    print("RESULT: FAIL " + "; ".join(problems[:6]))
    return 1


def renderer_contract_line() -> str:
    """One machine-readable line describing how the wireframe preview is made."""
    from PIL import Image

    svg = ROOT / "assets" / "wireframe-member-profile.svg"
    png = ROOT / "assets" / "wireframe-member-profile.png"
    m = re.search(r'viewBox="0 0 (\d+) (\d+)"', svg.read_text(encoding="utf-8"))
    svg_size = f"{m.group(1)}x{m.group(2)}" if m else "unknown"
    with Image.open(png) as img:
        png_size = f"{img.size[0]}x{img.size[1]}"
    # Read the evidence from the artifact itself, not from a log: the deliverable
    # is a Chromium render only if it kept the SVG stylesheet (many colours).
    # A PyMuPDF bitmap of the same viewBox has an order of magnitude fewer.
    from render_wireframe import MIN_DISTINCT_COLORS, distinct_colors

    renderer = ("chromium" if distinct_colors(png) >= MIN_DISTINCT_COLORS
                else "pymupdf-fallback")
    return f"RENDERER_CONTRACT png={png_size} svg={svg_size} renderer={renderer}"


if __name__ == "__main__":
    raise SystemExit(main())
