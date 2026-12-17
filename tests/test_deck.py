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


def _note_minutes(prs):
    """Per-slide minutes parsed from the '讲授时长：N 分钟｜' notes prefix."""
    out = []
    for i, slide in enumerate(prs.slides, start=1):
        text = slide.notes_slide.notes_text_frame.text.strip()
        m = re.match(r"^讲授时长：(\d+) 分钟｜", text)
        assert m, f"slide {i} notes lack the duration prefix"
        out.append(int(m.group(1)))
    return out


def test_notes_minutes_match_source_and_total_120(prs):
    # Rework round 1: per-slide minutes in the notes must add up to ~120 and
    # match the single content source slide by slide.
    minutes = _note_minutes(prs)
    assert minutes == [int(s["minutes"]) for s in C.SLIDES]
    assert len(minutes) == len(C.SLIDES) == 34
    assert C.total_minutes() == 120
    assert abs(sum(minutes) - 120) <= C.MINUTES_TOLERANCE
    assert sum(minutes) == 120
    # The Q&A is part of the count and lives in the closing slide's minutes.
    closing = prs.slides[len(prs.slides) - 1].notes_slide.notes_text_frame.text
    assert "答疑" in closing and minutes[-1] == 7


def test_cover_and_agenda_state_the_total_duration(prs):
    cover = slide_text(prs.slides[0])
    assert "授课 120 分钟" in cover and "全课 34 页" in cover and "答疑 5 分钟" in cover
    toc = next(slide_text(s) for s in prs.slides if "目录与页码" in slide_text(s))
    assert "合计 120 分钟" in toc and "全课 34 页" in toc and "答疑 5 分钟" in toc
    # The wrap-up footnote is computed from the real page order, not typed.
    assert "练习与速查（第 30–34 页）" in toc


def test_agenda_pages_shifted_after_inserting_winback_page(prs):
    assert C.chapter_pages() == {1: 4, 2: 6, 3: 10, 4: 15, 5: 17,
                                6: 19, 7: 21, 8: 24, 9: 26, 10: 28}
    assert "第 27 页 L1/L2 对照表" in slide_text(prs.slides[29])
    assert "第 23 页" in prs.slides[20].notes_slide.notes_text_frame.text
    assert "第 31 页" in prs.slides[1].notes_slide.notes_text_frame.text


def test_chapter7_has_one_dedicated_winback_page(prs):
    ch7 = [(i, slide_text(s)) for i, s in enumerate(prs.slides, start=1)
           if "§7" in slide_text(s)]
    assert [i for i, _ in ch7] == [21, 22, 23]
    winback = [(i, t) for i, t in ch7
               if "挽回" in t and "3 日内首联" in t]
    assert len(winback) == 1
    page, text = winback[0]
    assert page == 23
    for needle in ("触发条件", "会员经理动作", "降级", "暂停", "不续约",
                   "D0", "3 日内首联", "7 日内方案", "14 日内结案", "L3"):
        assert needle in text, needle
    # The renewal timeline is still there and points at the new page.
    assert "续约" in ch7[0][1] and "第 23 页" in prs.slides[20].notes_slide.notes_text_frame.text


def test_visible_duration_claims_match_notes(prs):
    minutes = _note_minutes(prs)
    for i, slide in enumerate(prs.slides, start=1):
        title_text = " ".join(
            sh.text_frame.text.strip() for sh in slide.shapes
            if sh.has_text_frame and 0.9 < sh.top / 914400 < 1.85
        )
        for claimed in re.findall(r"（(\d+) 分钟）", title_text):
            assert int(claimed) == minutes[i - 1], (i, claimed, minutes[i - 1])
    assert "三个情景判断（5 分钟）" in slide_text(prs.slides[29])
