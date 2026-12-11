"""Offline PDF fallback for the training deck: PPTX -> reportlab, no soffice.

The deliverable PDF in `deck/` is the LibreOffice export, pinned byte for byte
by `scripts/verify_manifest.json` and re-checkable from the public archive by
`scripts/fetch_and_verify.py`. This script is the *content* reproduction path
for machines that have no LibreOffice: it reads the shapes of the already built
PPTX with python-pptx and redraws them with reportlab.

What it guarantees
  * same page count as the deck (33);
  * same copy: every paragraph and table cell is drawn, so a text extraction of
    the result contains the same words;
  * layout is approximate by design - the CID font metrics differ from the
    Microsoft YaHei metrics used by the deck, so line breaks may differ. It is
    not byte-identical to the soffice export and is not meant to be.

No external process is started: no soffice, no LibreOffice, no Chromium, no
subprocess at all. The Chinese font is reportlab's built-in CID font
STSong-Light (UnicodeCIDFont); its CMap ships with reportlab, so no system font
file, no font download and no install path is involved. U+00B7 (the "·"
separator) is drawn as U+30FB because the CID font maps it to the same glyph;
PyMuPDF extracts both as "·", so the text stays identical.

Default output is `preview/fallback.pdf` (gitignored). The deliverable
`deck/member-manager-training-deck.pdf` is never overwritten: an explicit
--out pointing at it is refused.

Usage:
  python scripts/export_pdf_fallback.py [--pptx P] [--out P]
Final line:
  RESULT: PASS pages=33 pdf_pages=33
"""

from __future__ import annotations

import argparse
import hashlib
import io
import re
from pathlib import Path

import reportlab
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE, MSO_SHAPE_TYPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from reportlab import rl_config
from reportlab.lib.utils import ImageReader
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.cidfonts import UnicodeCIDFont
from reportlab.pdfbase.pdfmetrics import stringWidth
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.pdfgen import canvas

# Deterministic output: fixed document id and creation date, so two runs on the
# same tree produce the same bytes. That is what makes the sha256 line below
# meaningful as evidence rather than a timestamp in disguise.
rl_config.invariant = 1

ROOT = Path(__file__).resolve().parents[1]
PPTX_PATH = ROOT / "deck" / "member-manager-training-deck.pptx"
DELIVERABLE_PDF = ROOT / "deck" / "member-manager-training-deck.pdf"
DEFAULT_OUT = ROOT / "preview" / "fallback.pdf"

FONT = "STSong-Light"
# reportlab ships Vera.ttf; it is used only for the few symbols the CJK CID font
# lacks (currently the ellipsis). It is package data, not a system font.
TTF_FONT = "Vera"
TTF_CHARS = set("\u2026")
# The deck writes U+00B7; the CID font has the same glyph at U+30FB and PyMuPDF
# extracts it back as U+00B7.
DRAW_TRANS = str.maketrans({"\u00b7": "\u30fb"})
EMU_PER_PT = 914400.0 / 72.0

# All layout maths below stays in PPTX coordinates (origin top-left, y grows
# down). Only these primitives convert to PDF's bottom-left origin.
_PAGE_H = 540.0


def _pdf_y(top_down_y: float, height: float = 0.0) -> float:
    return _PAGE_H - top_down_y - height

NO_BREAK_BEFORE = set("，。、；：！？）》」』】%…·")
LINE = (0.847, 0.874, 0.910)
INK = (0.12, 0.15, 0.24)


_FONTS_READY = False


def register_fonts() -> None:
    """CID font for Chinese plus the packaged Vera face for missing symbols."""
    global _FONTS_READY
    if _FONTS_READY:
        return
    pdfmetrics.registerFont(UnicodeCIDFont(FONT))
    vera = Path(reportlab.__file__).resolve().parent / "fonts" / "Vera.ttf"
    pdfmetrics.registerFont(TTFont(TTF_FONT, str(vera)))
    _FONTS_READY = True


def _prepare(text: str) -> str:
    """Substitute the one character the CID font cannot draw, before layout.

    U+2318 (command key) has no glyph in any CID font reportlab knows, so the
    fallback writes the standard ASCII form "Cmd+K". Everything else is drawn
    verbatim.
    """
    return text.replace("\u2318K", "Cmd+K").replace("\u2318", "Cmd")


def _segments(text: str):
    """Split a line into (font, chunk) runs: CJK font except the symbol set."""
    font = FONT
    buf = ""
    for ch in text:
        want = TTF_FONT if ch in TTF_CHARS else FONT
        if want != font and buf:
            yield font, buf
            buf = ""
        font = want
        buf += ch
    if buf:
        yield font, buf


def text_width(text: str, size: float) -> float:
    return sum(stringWidth(chunk, font, size) for font, chunk in _segments(text))


def emu(value) -> float:
    """English Metric Unit -> PDF points (1 pt = 12700 EMU)."""
    return float(value or 0) / EMU_PER_PT


def _color(rgb):
    if rgb is None:
        return None
    return (rgb[0] / 255.0, rgb[1] / 255.0, rgb[2] / 255.0)


def fill_color(shape):
    try:
        if shape.fill.type == 1:  # MSO_FILL.SOLID
            return _color(shape.fill.fore_color.rgb)
    except Exception:
        return None
    return None


def line_color(shape):
    try:
        if shape.line.fill.type == 1:
            return _color(shape.line.color.rgb)
    except Exception:
        return None
    return None


def _space_pt(length) -> float:
    if length is None:
        return 0.0
    try:
        return float(length.pt)
    except Exception:
        return 0.0


def _run_style(run, default_size=14.0):
    size = run.font.size.pt if run.font.size is not None else default_size
    bold = bool(run.font.bold)
    color = INK
    try:
        if run.font.color is not None and run.font.color.type is not None:
            color = _color(run.font.color.rgb) or INK
    except Exception:
        pass
    return float(size), bold, color


def wrap_text(text: str, size: float, max_w: float):
    """Greedy wrap by character; closing punctuation may hang past the edge."""
    if max_w <= 1:
        return [text]
    lines = []
    cur = ""
    cur_w = 0.0
    for ch in text:
        if ch == "\n":
            lines.append(cur)
            cur, cur_w = "", 0.0
            continue
        w = text_width(ch, size)
        if cur and cur_w + w > max_w and ch not in NO_BREAK_BEFORE:
            lines.append(cur)
            cur, cur_w = "", 0.0
        cur += ch
        cur_w += w
    if cur:
        lines.append(cur)
    return lines or [""]


def _paragraph_lines(paragraph, inner_w: float, force_wrap: bool):
    text = _prepare("".join(run.text for run in paragraph.runs))
    if not text:
        return None
    first = paragraph.runs[0] if paragraph.runs else None
    size, bold, color = _run_style(first) if first is not None else (14.0, False, INK)
    if force_wrap:
        lines = wrap_text(text, size, inner_w)
    else:
        lines = text.split("\n")
    ls = paragraph.line_spacing
    if isinstance(ls, (int, float)):
        line_h = size * 1.2 * float(ls)
    elif ls is not None:
        line_h = float(ls.pt)
    else:
        line_h = size * 1.2
    return {
        "text": text,
        "lines": lines,
        "size": size,
        "bold": bold,
        "color": color,
        "line_h": line_h,
        "before": _space_pt(paragraph.space_before),
        "after": _space_pt(paragraph.space_after),
        "align": paragraph.alignment,
    }


def _draw_text(c, text: str, x: float, y: float, size: float, bold: bool) -> None:
    for font, chunk in _segments(text):
        c.setFont(font, size)
        if bold:
            # Faux bold: fill + stroke in the same colour. A separate bold face
            # would need a font file, which this path deliberately avoids.
            c.drawString(x, y, chunk, mode=2)
        else:
            c.drawString(x, y, chunk)
        x += stringWidth(chunk, font, size)


def _draw_line(c, text: str, x: float, y: float, size: float, bold: bool, color) -> None:
    if not text:
        return
    c.setFillColorRGB(*color)
    if bold:
        c.setStrokeColorRGB(*color)
        c.setLineWidth(max(0.25, size * 0.028))
    _draw_text(c, text.translate(DRAW_TRANS), x, _PAGE_H - y, size, bold)


def draw_text_frame(c, tf, x: float, y: float, w: float, h: float,
                    *, anchor=None, default_size: float = 14.0) -> None:
    ml = emu(tf.margin_left)
    mr = emu(tf.margin_right)
    mt = emu(tf.margin_top)
    mb = emu(tf.margin_bottom)
    inner_x = x + ml
    inner_w = max(1.0, w - ml - mr)
    inner_h = max(1.0, h - mt - mb)
    force_wrap = tf.word_wrap is not False

    paras = []
    for p in tf.paragraphs:
        info = _paragraph_lines(p, inner_w, force_wrap)
        if info is None or not info["lines"]:
            continue
        if info["size"] == 14.0 and default_size != 14.0:
            info["size"] = default_size
        paras.append(info)

    if not paras:
        return

    # Table cells shrink instead of spilling into the next row.
    if anchor == MSO_ANCHOR.MIDDLE:
        for info in paras:
            total = info["before"] + info["after"] + len(info["lines"]) * info["line_h"]
            if total > inner_h:
                size = info["size"]
                while size > 7.0:
                    size -= 0.5
                    lines = wrap_text(info["text"], size, inner_w)
                    if len(lines) * size * 1.2 + info["before"] + info["after"] <= inner_h:
                        info["lines"] = lines
                        info["size"] = size
                        info["line_h"] = size * 1.2
                        break

    total_h = sum(p["before"] + p["after"] + len(p["lines"]) * p["line_h"] for p in paras)
    if anchor == MSO_ANCHOR.MIDDLE:
        cursor = y + mt + max(0.0, (inner_h - total_h) / 2.0)
    elif anchor == MSO_ANCHOR.BOTTOM:
        cursor = y + mt + max(0.0, inner_h - total_h)
    else:
        cursor = y + mt

    for info in paras:
        cursor += info["before"]
        size = info["size"]
        for text in info["lines"]:
            baseline = cursor + size * 0.86
            width = text_width(text.translate(DRAW_TRANS), size)
            align = info["align"]
            if align == PP_ALIGN.RIGHT:
                tx = inner_x + inner_w - width
            elif align == PP_ALIGN.CENTER:
                tx = inner_x + max(0.0, (inner_w - width) / 2.0)
            else:
                tx = inner_x
            _draw_line(c, text, tx, baseline, size, info["bold"], info["color"])
            cursor += info["line_h"]
        cursor += info["after"]


def draw_table(c, shape) -> None:
    table = shape.table
    left, top = emu(shape.left), emu(shape.top)
    xs = [left]
    for col in table.columns:
        xs.append(xs[-1] + emu(col.width))
    ys = [top]
    for row in table.rows:
        ys.append(ys[-1] + emu(row.height))

    for r_i in range(len(table.rows)):
        for c_i in range(len(table.columns)):
            cell = table.cell(r_i, c_i)
            fill = None
            try:
                if cell.fill.type == 1:
                    fill = _color(cell.fill.fore_color.rgb)
            except Exception:
                fill = None
            x0, y0 = xs[c_i], ys[r_i]
            w, h = xs[c_i + 1] - x0, ys[r_i + 1] - y0
            if fill is not None:
                c.setFillColorRGB(*fill)
                c.rect(x0, _pdf_y(y0, h), w, h, stroke=0, fill=1)
            c.setStrokeColorRGB(*LINE)
            c.setLineWidth(0.4)
            c.rect(x0, _pdf_y(y0, h), w, h, stroke=1, fill=0)
            draw_text_frame(c, cell.text_frame, x0, y0, w, h,
                            anchor=cell.vertical_anchor or MSO_ANCHOR.MIDDLE)


def draw_picture(c, shape) -> None:
    try:
        reader = ImageReader(io.BytesIO(shape.image.blob))
        c.drawImage(reader, emu(shape.left), _pdf_y(emu(shape.top), emu(shape.height)),
                    emu(shape.width), emu(shape.height),
                    preserveAspectRatio=False, anchor="c")
    except Exception as exc:  # a missing image must not hide the rest of the deck
        print(f"WARN picture skipped: {exc}")


def draw_shape(c, shape) -> None:
    left, top = emu(shape.left), emu(shape.top)
    w, h = emu(shape.width), emu(shape.height)

    if shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
        draw_picture(c, shape)
        return
    if getattr(shape, "has_table", False) and shape.has_table:
        draw_table(c, shape)
        return

    fill = fill_color(shape)
    stroke = line_color(shape)
    if fill is not None or stroke is not None:
        if fill is not None:
            c.setFillColorRGB(*fill)
        if stroke is not None:
            c.setStrokeColorRGB(*stroke)
            c.setLineWidth(0.75)
        rounded = False
        try:
            rounded = shape.auto_shape_type == MSO_SHAPE.ROUNDED_RECTANGLE
        except Exception:
            rounded = shape.name.startswith("Rounded")
        if rounded:
            c.roundRect(left, _pdf_y(top, h), w, h, min(6.0, h / 2.0),
                        stroke=1 if stroke is not None else 0,
                        fill=1 if fill is not None else 0)
        else:
            c.rect(left, _pdf_y(top, h), w, h,
                   stroke=1 if stroke is not None else 0,
                   fill=1 if fill is not None else 0)

    if shape.has_text_frame:
        draw_text_frame(c, shape.text_frame, left, top, w, h)


def render(pptx_path: Path, out_path: Path) -> dict:
    global _PAGE_H
    register_fonts()
    prs = Presentation(str(pptx_path))
    page_w = emu(prs.slide_width)
    page_h = emu(prs.slide_height)
    _PAGE_H = page_h
    out_path.parent.mkdir(parents=True, exist_ok=True)
    c = canvas.Canvas(str(out_path), pagesize=(page_w, page_h), pageCompression=1)
    c.setTitle("member-manager training deck (offline fallback)")
    c.setSubject("same pages and copy as the PPTX; layout approximate")
    pages = 0
    for slide in prs.slides:
        for shape in slide.shapes:
            draw_shape(c, shape)
        c.showPage()
        pages += 1
    c.save()
    return {"pages": pages, "pdf_bytes": out_path.stat().st_size}


def check_pdf(out_path: Path):
    """Read the PDF back with PyMuPDF when available: pages and text-bearing pages."""
    try:
        import fitz
    except Exception:
        return -1, -1
    doc = fitz.open(str(out_path))
    text_pages = sum(1 for i in range(doc.page_count) if doc[i].get_text().strip())
    return doc.page_count, text_pages


def _norm(text: str) -> str:
    return re.sub(r"\s+", "", text).replace("\u30fb", "\u00b7")


def check_copy(prs, out_path: Path):
    """Every text run of the PPTX must be findable on its PDF page.

    Returns (missing, total): text runs (paragraphs and table cells) whose words
    are absent from the page text. Whitespace is ignored, because wrapping is
    approximate. This is the machine-checkable part of "same copy".
    """
    import fitz

    doc = fitz.open(str(out_path))
    missing = []
    total = 0
    for index, slide in enumerate(prs.slides):
        page = _norm(doc[index].get_text()) if index < doc.page_count else ""
        texts = []
        for shape in slide.shapes:
            if shape.has_text_frame:
                texts.extend("".join(r.text for r in p.runs)
                             for p in shape.text_frame.paragraphs)
            if getattr(shape, "has_table", False) and shape.has_table:
                for row in shape.table.rows:
                    texts.extend(cell.text for cell in row.cells)
        for raw in texts:
            target = _norm(_prepare(raw))
            if not target:
                continue
            total += 1
            if target not in page:
                missing.append((index + 1, raw[:32]))
    return missing, total


def main(argv=None) -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--pptx", default=str(PPTX_PATH))
    ap.add_argument("--out", default=str(DEFAULT_OUT))
    args = ap.parse_args(argv)

    pptx_path = Path(args.pptx)
    out_path = Path(args.out)
    if out_path.resolve() == DELIVERABLE_PDF.resolve():
        print("RESULT: FAIL --out points at the deliverable PDF; use a scratch path "
              "(the deliverable is the LibreOffice export pinned by the manifest)")
        return 2
    if not pptx_path.exists():
        print(f"RESULT: FAIL missing PPTX {pptx_path}")
        return 2

    meta = render(pptx_path, out_path)
    pages = meta["pages"]
    pdf_pages, text_pages = check_pdf(out_path)
    prs = Presentation(str(pptx_path))
    copy_missing, copy_total = check_copy(prs, out_path) if pdf_pages > 0 else ([], 0)
    digest = hashlib.sha256(out_path.read_bytes()).hexdigest()

    def rel(p: Path) -> str:
        try:
            return p.resolve().relative_to(ROOT).as_posix()
        except ValueError:
            return p.name

    print(f"PPTX  {rel(pptx_path)}  slides={pages}")
    print(f"PDF   {rel(out_path)}  pages={pdf_pages}  bytes={meta['pdf_bytes']}  sha256={digest}")
    print(f"FONT  {FONT} (UnicodeCIDFont; CMap from reportlab, no font file)")
    print("EXTERNAL_PROCESSES 0")
    if pdf_pages < 0:
        print("CHECK text_pages=skipped (PyMuPDF not installed)")
        ok = True
    else:
        deck_pages = len(prs.slides)
        print(f"CHECK text_pages={text_pages}/{pages}")
        print(f"CHECK copy_paragraphs={copy_total - len(copy_missing)}/{copy_total}")
        for page_no, text in copy_missing[:5]:
            print(f"  MISSING p{page_no}: {text}")
        ok = (pdf_pages == pages == deck_pages and text_pages == pages
              and not copy_missing)
    if not ok:
        print(f"RESULT: FAIL pages={pages} pdf_pages={pdf_pages}")
        return 1
    print(f"RESULT: PASS pages={pages} pdf_pages={pdf_pages}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
