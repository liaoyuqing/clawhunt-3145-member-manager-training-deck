"""Structural checks on the generated deck."""

from __future__ import annotations

import re
from pathlib import Path

import pytest
from pptx import Presentation

import deck_content as C

ROOT = Path(__file__).resolve().parents[1]
PPTX = ROOT / "deck" / "member-manager-training-deck.pptx"
PDF = ROOT / "deck" / "member-manager-training-deck.pdf"


@pytest.fixture(scope="module")
def prs():
    assert PPTX.exists(), "run scripts/build_deck.py first"
    return Presentation(str(PPTX))


def slide_text(slide) -> str:
    parts = []
    for shape in slide.shapes:
        if shape.has_text_frame:
            parts.append(shape.text_frame.text)
        elif getattr(shape, "has_table", False) and shape.has_table:
            for row in shape.table.rows:
                parts.extend(cell.text for cell in row.cells)
    return "\n".join(parts)


def test_page_count_in_range(prs):
    assert 30 <= len(prs.slides) <= 35


def test_pdf_exists_and_matches(prs):
    import fitz

    assert PDF.exists()
    doc = fitz.open(str(PDF))
    assert doc.page_count == len(prs.slides)


def test_every_slide_has_notes(prs):
    missing = [
        i
        for i, slide in enumerate(prs.slides, start=1)
        if not (slide.has_notes_slide and slide.notes_slide.notes_text_frame.text.strip())
    ]
    assert missing == []


def test_notes_are_substantive(prs):
    short = []
    for i, slide in enumerate(prs.slides, start=1):
        text = slide.notes_slide.notes_text_frame.text.strip()
        if len(text) < 40:
            short.append((i, len(text)))
    assert short == []


def test_ten_chapters_in_order(prs):
    seen = []
    for slide in prs.slides:
        m = re.search(r"§(\d{1,2})", slide_text(slide))
        if m:
            n = int(m.group(1))
            if not seen or seen[-1] != n:
                seen.append(n)
    assert seen == list(range(1, 11))


def test_agenda_page_numbers_match_reality(prs):
    # What the deck really looks like: first page of each chapter, read back
    # from the footer that every slide carries.
    actual = {}
    for idx, slide in enumerate(prs.slides, start=1):
        m = re.search(r"§(\d{1,2})", slide_text(slide))
        if m:
            actual.setdefault(int(m.group(1)), idx)
    assert actual == C.chapter_pages(), "chapter start pages drifted from SLIDES order"

    toc_text = next(slide_text(s) for s in prs.slides if "目录与页码" in slide_text(s))
    for no, title, page in C.agenda_lines():
        assert title in toc_text, f"chapter {title} missing from agenda"
        assert page == actual[no], f"agenda page for {title} is stale"
        assert re.search(rf"(?<!\d){page}(?!\d)", toc_text), f"page {page} not printed"


def test_toc_rows_are_ten(prs):
    toc = next(s for s in prs.slides if "目录与页码" in slide_text(s))
    rows = [sh.text_frame.text.strip() for sh in toc.shapes if sh.has_text_frame]
    numbered = {r for r in rows if re.fullmatch(r"0\d|10", r)}
    assert numbered == {f"{i:02d}" for i in range(1, 11)}


def test_four_card_examples(prs):
    titles = []
    for slide in prs.slides:
        for shape in slide.shapes:
            if shape.has_text_frame:
                titles.append(shape.text_frame.text.strip())
    joined = "\n".join(titles)
    for needle in ("能力卡 · 好例", "能力卡 · 坏例", "需求卡 · 好例", "需求卡 · 坏例"):
        assert needle in joined


def test_l1_l2_difference_table(prs):
    for slide in prs.slides:
        for shape in slide.shapes:
            if getattr(shape, "has_table", False) and shape.has_table:
                rows = [[c.text.strip() for c in r.cells] for r in list(shape.table.rows)]
                if rows and rows[0][:3] == ["能力项", "L1（见习）", "L2（独立）"]:
                    body = {r[0]: r for r in rows[1:]}
                    send = body["向会员直接发送对接话术"]
                    assert send[1] == "不可以"
                    assert send[2] == "可以"
                    return
    pytest.fail("L1/L2 permission table not found")


def test_wireframe_slide_embeds_png(prs):
    images = [
        s for s in prs.slides
        for shape in s.shapes if shape.shape_type == 13  # MSO_SHAPE_TYPE.PICTURE
    ]
    assert images
