"""Build the member-manager training deck: PPTX + PDF + agenda page numbers.

Usage:  python scripts/build_deck.py

Page numbers on the agenda slide are computed from ``deck_content.SLIDES`` at
build time, so they always match the real slide order.
"""

from __future__ import annotations

import hashlib
import json
import os
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Emu, Inches, Pt
from pptx.oxml.ns import qn

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "scripts"))

import deck_content as C  # noqa: E402

PPTX_PATH = ROOT / "deck" / "member-manager-training-deck.pptx"
PDF_PATH = ROOT / "deck" / "member-manager-training-deck.pdf"
META_PATH = ROOT / "deck" / "build_meta.json"

NAVY = RGBColor(0x12, 0x23, 0x3B)
INK = RGBColor(0x1F, 0x2D, 0x3D)
GRAY = RGBColor(0x5A, 0x67, 0x78)
LIGHT = RGBColor(0xF2, 0xF5, 0xF9)
LINE = RGBColor(0xD8, 0xDF, 0xE8)
ACCENT = RGBColor(0x2F, 0x6F, 0xEB)
GOOD = RGBColor(0x0E, 0x8A, 0x5F)
BAD = RGBColor(0xB4, 0x3A, 0x2E)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)

FONT = "Microsoft YaHei"
SLIDE_W = Inches(13.333)
SLIDE_H = Inches(7.5)
TOTAL = len(C.SLIDES)
TOTAL_MINUTES = C.total_minutes()


def cover_timing_text():
    """Prominent total-time line on the cover, derived from SLIDES."""
    return (f"授课 {TOTAL_MINUTES} 分钟 · 全课 {TOTAL} 页"
            f"（含第 {TOTAL} 页答疑 5 分钟）")


def practice_footer_text():
    """Agenda footnote: the wrap-up page span is computed, never typed by hand."""
    pages = C.practice_pages()
    span = f"第 {pages[0]}–{pages[-1]} 页" if pages else "见正文"
    return f"练习与速查（{span}）：情景判断、考核表、常见错误、红线十条、下一步"


def _set_cjk(run, size=None, bold=None, color=None, font=FONT):
    f = run.font
    f.name = font
    if size is not None:
        f.size = Pt(size)
    if bold is not None:
        f.bold = bold
    if color is not None:
        f.color.rgb = color
    rPr = run._r.get_or_add_rPr()
    ea = rPr.find(qn("a:ea"))
    if ea is None:
        ea = rPr.makeelement(qn("a:ea"), {})
        rPr.append(ea)
    ea.set("typeface", font)


def textbox(slide, x, y, w, h, *, wrap=True):
    tb = slide.shapes.add_textbox(x, y, w, h)
    tf = tb.text_frame
    tf.word_wrap = wrap
    tf.margin_left = 0
    tf.margin_right = 0
    tf.margin_top = 0
    tf.margin_bottom = 0
    return tb, tf


def add_para(tf, text, *, size=14, bold=False, color=INK, space_before=0,
             space_after=4, align=PP_ALIGN.LEFT, first=False, line=None):
    p = tf.paragraphs[0] if first else tf.add_paragraph()
    p.alignment = align
    p.space_before = Pt(space_before)
    p.space_after = Pt(space_after)
    if line:
        p.line_spacing = line
    r = p.add_run()
    r.text = text
    _set_cjk(r, size, bold, color)
    return p


def add_rect(slide, x, y, w, h, fill, line=None, shape=MSO_SHAPE.RECTANGLE):
    shp = slide.shapes.add_shape(shape, x, y, w, h)
    shp.fill.solid()
    shp.fill.fore_color.rgb = fill
    if line is None:
        shp.line.fill.background()
    else:
        shp.line.color.rgb = line
        shp.line.width = Pt(0.75)
    shp.shadow.inherit = False
    return shp


def new_slide(prs, blank_layout=None):
    layout = blank_layout or prs.slide_layouts[6]
    return prs.slides.add_slide(layout)


def chrome(slide, spec, page_no):
    """Kicker, title, rule and footer shared by content slides."""
    kicker = spec.get("kicker", "")
    if kicker:
        _, tf = textbox(slide, Inches(0.85), Inches(0.55), Inches(9.5), Inches(0.35))
        add_para(tf, kicker, size=12, bold=True, color=ACCENT, first=True)

    _, tf = textbox(slide, Inches(0.85), Inches(0.95), Inches(11.6), Inches(0.9))
    add_para(tf, spec["title"], size=30, bold=True, color=NAVY, first=True)

    add_rect(slide, Inches(0.85), Inches(1.86), Inches(1.2), Inches(0.05), ACCENT)

    lead = spec.get("lead", "")
    if lead:
        _, tf = textbox(slide, Inches(0.85), Inches(2.02), Inches(11.6), Inches(0.5))
        add_para(tf, lead, size=14, color=GRAY, first=True)

    # footer
    add_rect(slide, Inches(0.85), Inches(6.95), Inches(11.63), Inches(0.01), LINE)
    tag = C.CHAPTERS[spec["chapter"] - 1]["tag"] if spec.get("chapter") else "课程"
    label = spec.get("kicker", "") or spec["title"]
    _, tf = textbox(slide, Inches(0.85), Inches(7.03), Inches(8.0), Inches(0.3))
    add_para(tf, f"{tag}  {C.DECK_TITLE}", size=9, color=GRAY, first=True)
    _, tf = textbox(slide, Inches(10.4), Inches(7.03), Inches(2.08), Inches(0.3))
    add_para(tf, f"{page_no} / {TOTAL}", size=9, color=GRAY, first=True,
             align=PP_ALIGN.RIGHT)


def render_cover(prs, spec, page_no):
    slide = new_slide(prs)
    add_rect(slide, 0, 0, SLIDE_W, SLIDE_H, NAVY)
    add_rect(slide, Inches(0.9), Inches(2.28), Inches(1.4), Inches(0.06), ACCENT)

    _, tf = textbox(slide, Inches(0.9), Inches(1.55), Inches(11.5), Inches(0.6))
    add_para(tf, "内部培训 · 会员经理", size=14, bold=True, color=RGBColor(0x8F, 0xB4, 0xF0), first=True)

    _, tf = textbox(slide, Inches(0.9), Inches(2.55), Inches(11.5), Inches(1.0))
    add_para(tf, spec["title"], size=52, bold=True, color=WHITE, first=True)

    _, tf = textbox(slide, Inches(0.9), Inches(3.62), Inches(11.5), Inches(0.7))
    add_para(tf, spec["subtitle"], size=28, color=RGBColor(0xD6, 0xE2, 0xF5), first=True)

    _, tf = textbox(slide, Inches(0.9), Inches(4.62), Inches(11.5), Inches(0.5))
    add_para(tf, spec["lead"], size=15, color=RGBColor(0xA9, 0xBC, 0xD6), first=True)

    _, tf = textbox(slide, Inches(0.9), Inches(5.12), Inches(11.5), Inches(0.4))
    add_para(tf, cover_timing_text(), size=17, bold=True, color=RGBColor(0x8F, 0xB4, 0xF0), first=True)

    add_rect(slide, Inches(0.9), Inches(5.62), Inches(11.5), Inches(0.01), RGBColor(0x35, 0x4A, 0x67))
    _, tf = textbox(slide, Inches(0.9), Inches(5.8), Inches(11.5), Inches(0.5))
    add_para(tf, spec["footnote"], size=11, color=RGBColor(0x8D, 0x9E, 0xB5), first=True)

    _, tf = textbox(slide, Inches(0.9), Inches(6.96), Inches(11.5), Inches(0.35))
    add_para(tf, f"{page_no} / {TOTAL}", size=10, color=RGBColor(0x76, 0x88, 0x9F), first=True,
             align=PP_ALIGN.RIGHT)
    return slide


def render_toc(prs, spec, page_no):
    slide = new_slide(prs)
    chrome(slide, spec, page_no)
    rows = C.agenda_lines()
    col_w = Inches(5.55)
    for i, (no, title, page) in enumerate(rows):
        col = i // 5
        row = i % 5
        x = Inches(0.85) + col * (col_w + Inches(0.5))
        y = Inches(2.62) + row * Inches(0.72)
        _, tf = textbox(slide, x, y, Inches(0.6), Inches(0.4))
        add_para(tf, f"{no:02d}", size=16, bold=True, color=ACCENT, first=True)
        _, tf = textbox(slide, x + Inches(0.62), y, Inches(3.5), Inches(0.4))
        add_para(tf, title, size=15, color=INK, first=True)
        _, tf = textbox(slide, x + Inches(4.15), y, Inches(1.35), Inches(0.4))
        add_para(tf, str(page), size=16, bold=True, color=NAVY, first=True, align=PP_ALIGN.RIGHT)
        add_rect(slide, x, y + Inches(0.42), col_w, Inches(0.008), LINE)

    _, tf = textbox(slide, Inches(0.85), Inches(6.35), Inches(11.6), Inches(0.4))
    add_para(tf, practice_footer_text(), size=12, color=GRAY, first=True)
    return slide


def render_bullets(prs, spec, page_no):
    slide = new_slide(prs)
    chrome(slide, spec, page_no)
    bullets = spec["bullets"]
    top = Inches(2.62)
    avail = 4.1
    step = avail / max(len(bullets), 1)
    for i, b in enumerate(bullets):
        y = top + Inches(step * i)
        add_rect(slide, Inches(0.85), y + Inches(0.06), Inches(0.05), Inches(0.28), ACCENT)
        _, tf = textbox(slide, Inches(1.05), y, Inches(11.2), Inches(0.34))
        add_para(tf, b["t"], size=17, bold=True, color=NAVY, first=True)
        if b.get("d"):
            _, tf = textbox(slide, Inches(1.05), y + Inches(0.36), Inches(11.2), Inches(0.3))
            add_para(tf, b["d"], size=13, color=GRAY, first=True)
    return slide


def _cell_text(cell, text, *, size=12, bold=False, color=INK, align=PP_ALIGN.LEFT):
    cell.margin_left = Inches(0.09)
    cell.margin_right = Inches(0.09)
    cell.margin_top = Inches(0.03)
    cell.margin_bottom = Inches(0.03)
    cell.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf = cell.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.alignment = align
    r = p.add_run()
    r.text = text
    _set_cjk(r, size, bold, color)


def render_table(prs, spec, page_no):
    slide = new_slide(prs)
    chrome(slide, spec, page_no)
    t = spec["table"]
    rows = len(t["rows"]) + 1
    cols = len(t["cols"])
    left, top = Inches(0.85), Inches(2.6)
    width = Inches(11.63)
    n_rows_body = len(t["rows"])
    height = Inches(min(4.1, 0.42 * rows))
    shape = slide.shapes.add_table(rows, cols, left, top, width, height)
    table = shape.table

    widths = t.get("widths") or [1.0] * cols
    scale = 11.63 / sum(widths)
    for i, w in enumerate(widths):
        table.columns[i].width = Inches(w * scale)

    body_size = 12 if n_rows_body <= 6 else 11
    body_h = min(0.70, max(0.34, 3.50 / max(n_rows_body, 1)))
    for r_i, row in enumerate([t["cols"]] + t["rows"]):
        table.rows[r_i].height = Inches(min(0.55, body_h + 0.06) if r_i == 0 else body_h)
        for c_i, val in enumerate(row):
            cell = table.cell(r_i, c_i)
            cell.fill.solid()
            if r_i == 0:
                cell.fill.fore_color.rgb = NAVY
                _cell_text(cell, str(val), size=12, bold=True, color=WHITE)
            else:
                cell.fill.fore_color.rgb = WHITE if r_i % 2 else LIGHT
                bold = c_i == 0
                color = NAVY if c_i == 0 else INK
                _cell_text(cell, str(val), size=body_size, bold=bold, color=color)
    return slide


def render_cards(prs, spec, page_no):
    slide = new_slide(prs)
    chrome(slide, spec, page_no)
    card = spec["cards"][0]
    tone = GOOD if card["tone"] == "good" else BAD
    tint = RGBColor(0xEA, 0xF6, 0xF0) if card["tone"] == "good" else RGBColor(0xFB, 0xEC, 0xEA)

    x0, y0, w0 = Inches(0.85), Inches(2.6), Inches(7.35)
    add_rect(slide, x0, y0, w0, Inches(4.1), WHITE, line=LINE)
    add_rect(slide, x0, y0, Inches(0.09), Inches(4.1), tone)

    _, tf = textbox(slide, x0 + Inches(0.32), y0 + Inches(0.18), Inches(6.7), Inches(0.3))
    add_para(tf, card["badge"], size=11, bold=True, color=tone, first=True)

    _, tf = textbox(slide, x0 + Inches(0.32), y0 + Inches(0.5), Inches(6.7), Inches(0.8))
    add_para(tf, card["title"], size=19, bold=True, color=NAVY, first=True)

    fy = y0 + Inches(1.42)
    for k, (label, value) in enumerate(card["fields"]):
        y = fy + Inches(0.42 * k)
        _, tf = textbox(slide, x0 + Inches(0.32), y, Inches(1.35), Inches(0.32))
        add_para(tf, label, size=11, bold=True, color=GRAY, first=True)
        _, tf = textbox(slide, x0 + Inches(1.72), y, Inches(5.3), Inches(0.34))
        add_para(tf, value, size=11, color=INK, first=True)

    # why box
    bx, bw = Inches(8.55), Inches(3.95)
    add_rect(slide, bx, y0, bw, Inches(4.1), tint)
    _, tf = textbox(slide, bx + Inches(0.28), y0 + Inches(0.2), bw - Inches(0.56), Inches(0.3))
    add_para(tf, "为什么这样写", size=12, bold=True, color=tone, first=True)
    _, tf = textbox(slide, bx + Inches(0.28), y0 + Inches(0.62), bw - Inches(0.56), Inches(3.2))
    for i, w in enumerate(card["why"]):
        add_para(tf, f"·  {w}", size=12, color=INK, first=(i == 0), space_after=9)
    return slide


def render_wireframe(prs, spec, page_no):
    slide = new_slide(prs)
    chrome(slide, spec, page_no)
    img = ROOT / spec["image"]
    if not img.exists():
        raise SystemExit(f"missing wireframe image: {img}")
    pic = slide.shapes.add_picture(str(img), Inches(0.85), Inches(2.52), width=Inches(6.85))
    pic.line.color.rgb = LINE
    pic.line.width = Pt(0.75)

    _, tf = textbox(slide, Inches(8.25), Inches(2.62), Inches(4.2), Inches(3.9))
    add_para(tf, "看这张图时的四个关注点", size=12, bold=True, color=ACCENT, first=True,
             space_after=8)
    for c in spec["callouts"]:
        add_para(tf, f"·  {c}", size=11, color=INK, space_after=9)
    return slide


def render_closing(prs, spec, page_no):
    slide = new_slide(prs)
    chrome(slide, spec, page_no)
    bullets = spec["bullets"]
    top = Inches(2.55)
    for i, b in enumerate(bullets):
        y = top + Inches(0.85 * i)
        add_rect(slide, Inches(0.85), y, Inches(0.55), Inches(0.55), LIGHT, shape=MSO_SHAPE.ROUNDED_RECTANGLE)
        _, tf = textbox(slide, Inches(0.85), y + Inches(0.1), Inches(0.55), Inches(0.35))
        add_para(tf, str(i + 1), size=14, bold=True, color=ACCENT, first=True, align=PP_ALIGN.CENTER)
        _, tf = textbox(slide, Inches(1.6), y + Inches(0.02), Inches(10.8), Inches(0.34))
        add_para(tf, b["t"], size=17, bold=True, color=NAVY, first=True)
        _, tf = textbox(slide, Inches(1.6), y + Inches(0.36), Inches(10.8), Inches(0.3))
        add_para(tf, b["d"], size=13, color=GRAY, first=True)
    return slide


RENDERERS = {
    "cover": render_cover,
    "toc": render_toc,
    "bullets": render_bullets,
    "table": render_table,
    "cards": render_cards,
    "wireframe": render_wireframe,
    "closing": render_closing,
}


def build_pptx() -> Path:
    prs = Presentation()
    prs.slide_width = SLIDE_W
    prs.slide_height = SLIDE_H
    for i, spec in enumerate(C.SLIDES, start=1):
        slide = RENDERERS[spec["kind"]](prs, spec, i)
        notes = C.notes_with_duration(spec)
        if not notes:
            raise SystemExit(f"slide {i} has empty speaker notes")
        slide.notes_slide.notes_text_frame.text = notes
    PPTX_PATH.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(PPTX_PATH))
    return PPTX_PATH


def find_soffice() -> str | None:
    """Locate LibreOffice without hard-coding any absolute path.

    Order: SOFFICE environment variable, then PATH, then the standard
    installation directories described by the ProgramFiles variables.
    """
    env = os.environ.get("SOFFICE")
    if env and Path(env).exists():
        return env
    found = shutil.which("soffice") or shutil.which("soffice.exe")
    if found:
        return found
    for var in ("ProgramFiles", "ProgramFiles(x86)", "ProgramW6432"):
        base = os.environ.get(var)
        if not base:
            continue
        cand = Path(base) / "LibreOffice" / "program" / "soffice.exe"
        if cand.exists():
            return str(cand)
    return None


def convert_pdf() -> Path:
    soffice = find_soffice()
    if not soffice:
        raise SystemExit(
            "LibreOffice (soffice) not found: set SOFFICE, put soffice on PATH, or\n"
            "install LibreOffice. The PPTX above is already complete. For a PDF with\n"
            "the same pages and copy (layout approximate) run:\n"
            "    python scripts/export_pdf_fallback.py\n"
            "The deliverable deck/member-manager-training-deck.pdf stays the soffice\n"
            "export pinned by scripts/verify_manifest.json."
        )

    if PDF_PATH.exists():
        PDF_PATH.unlink()
    # A throw-away profile keeps the working tree clean: LibreOffice writes a
    # few hundred cache files into whatever profile it is given.
    profile = Path(tempfile.mkdtemp(prefix="lo-profile-"))
    try:
        cmd = [
            soffice, "--headless", "--norestore",
            f"-env:UserInstallation={profile.as_uri()}",
            "--convert-to", "pdf:impress_pdf_Export",
            "--outdir", str(PPTX_PATH.parent),
            str(PPTX_PATH),
        ]
        res = subprocess.run(cmd, capture_output=True, text=True, timeout=300)
        if res.returncode != 0:
            sys.stderr.write(res.stdout + res.stderr)
            raise SystemExit(f"soffice convert failed rc={res.returncode}")
    finally:
        shutil.rmtree(profile, ignore_errors=True)
    if not PDF_PATH.exists():
        raise SystemExit("PDF was not produced")
    return PDF_PATH


def verify() -> dict:
    import fitz  # PyMuPDF

    prs = Presentation(str(PPTX_PATH))
    pages = len(prs.slides)
    notes_nonempty = sum(
        1 for s in prs.slides
        if s.has_notes_slide and s.notes_slide.notes_text_frame.text.strip()
    )
    doc = fitz.open(str(PDF_PATH))
    pdf_pages = doc.page_count
    meta = {
        "pages": pages,
        "pdf_pages": pdf_pages,
        "notes_nonempty": notes_nonempty,
        "total_minutes": C.total_minutes(),
        "minutes": [int(s["minutes"]) for s in C.SLIDES],
        "chapters": len(C.CHAPTERS),
        "chapter_pages": C.chapter_pages(),
        "pptx_bytes": PPTX_PATH.stat().st_size,
        "pdf_bytes": PDF_PATH.stat().st_size,
        "pptx_sha256": hashlib.sha256(PPTX_PATH.read_bytes()).hexdigest(),
        "pdf_sha256": hashlib.sha256(PDF_PATH.read_bytes()).hexdigest(),
    }
    META_PATH.write_text(json.dumps(meta, ensure_ascii=False, indent=2), encoding="utf-8")
    return meta


def main() -> int:
    # No PYTHONIOENCODING needed: collect_evidence runs children with -X utf8,
    # and a direct console run uses the console's own codepage.
    build_pptx()
    print(f"PPTX  {PPTX_PATH.relative_to(ROOT)}  {PPTX_PATH.stat().st_size:,} bytes  slides={TOTAL}")
    convert_pdf()
    print(f"PDF   {PDF_PATH.relative_to(ROOT)}  {PDF_PATH.stat().st_size:,} bytes")
    meta = verify()
    print(f"META  pages={meta['pages']} pdf_pages={meta['pdf_pages']} "
          f"notes={meta['notes_nonempty']}/{meta['pages']}")
    print(f"TIME  total_minutes={meta['total_minutes']} minutes={meta['minutes']}")
    print(f"TOC   {C.agenda_lines()}")
    print("RESULT: BUILD OK")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
