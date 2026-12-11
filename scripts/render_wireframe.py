"""Rasterise the editable wireframe SVG into the deliverable PNG preview.

Usage:  python scripts/render_wireframe.py          # deliverable path
        python scripts/render_wireframe.py --smoke  # fallback smoke test

The SVG is the source of truth (hand-editable: named <g> groups, one <text>
node per label, styling in <style>).

Rendering contract
  * assets/wireframe-member-profile.png (3200x2000) is produced ONLY by
    headless Chromium: SVG viewBox 1600x1000, device_scale_factor 2.0.
    That path needs the optional dependency (requirements-optional.txt).
  * The PyMuPDF path is a smoke test for machines without a browser. It renders
    at 1x (1600x1000, i.e. not the deliverable size), writes to preview/ and
    never to assets/, prints RENDERER pymupdf-fallback size=<w>x<h>, and its
    bitmap is not the deliverable (PyMuPDF ignores the SVG <style>).
"""

from __future__ import annotations

import argparse
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
SVG = ROOT / "assets" / "wireframe-member-profile.svg"
PNG = ROOT / "assets" / "wireframe-member-profile.png"
PREVIEW = ROOT / "preview" / "wireframe-member-profile.pymupdf.png"
SCALE = 2.0  # 1600x1000 -> 3200x2000
SMOKE_SCALE = 1.0  # fallback smoke renders 1600x1000, never the deliverable size
WIDTH, HEIGHT = 1600, 1000
DELIVERABLE_SIZE = (3200, 2000)
# Minimum distinct colours in the deliverable. Chromium applies the SVG
# stylesheet (gradients, tints) and yields >5000 colours; PyMuPDF ignores
# <style> and yields ~1300 for the same viewBox, so the metric separates them.
MIN_DISTINCT_COLORS = 2000


class RendererContractError(RuntimeError):
    """Raised when a render would break the deliverable contract."""


def render_with_chromium(target: Path = PNG, scale: float = SCALE) -> tuple[int, int]:
    from playwright.sync_api import sync_playwright

    if scale != SCALE:
        raise RendererContractError(f"chromium path must use scale={SCALE}, got {scale}")
    if target.resolve() == PNG.resolve() and target.suffix != ".png":
        raise RendererContractError("deliverable must stay a PNG")
    target.parent.mkdir(parents=True, exist_ok=True)
    with sync_playwright() as p:
        browser = p.chromium.launch()
        page = browser.new_page(viewport={"width": WIDTH, "height": HEIGHT},
                                device_scale_factor=SCALE)
        page.goto(SVG.as_uri())
        page.wait_for_timeout(200)
        page.screenshot(path=str(target), clip={"x": 0, "y": 0,
                                                "width": WIDTH, "height": HEIGHT})
        browser.close()
    from PIL import Image

    with Image.open(target) as im:
        size = im.size
        colors = len(im.convert("RGB").getcolors(maxcolors=WIDTH * HEIGHT * 4) or [])
    if target.resolve() == PNG.resolve() and size != DELIVERABLE_SIZE:
        raise RendererContractError(
            f"deliverable size {size} != {DELIVERABLE_SIZE}")
    if target.resolve() == PNG.resolve() and colors < MIN_DISTINCT_COLORS:
        raise RendererContractError(
            f"deliverable has {colors} distinct colours (< {MIN_DISTINCT_COLORS}); "
            "it was probably produced without the SVG stylesheet")
    return size


def distinct_colors(png: Path) -> int:
    from PIL import Image

    with Image.open(png) as im:
        return len(im.convert("RGB").getcolors(maxcolors=WIDTH * HEIGHT * 4) or [])


def render_with_mupdf(target: Path = PREVIEW, scale: float = SMOKE_SCALE) -> tuple[int, int]:
    import fitz

    if target.resolve() == PNG.resolve():
        raise RendererContractError(
            "the PyMuPDF fallback must never overwrite the deliverable PNG")
    if scale != SMOKE_SCALE:
        raise RendererContractError(
            f"the fallback smoke must render at scale={SMOKE_SCALE}, got {scale}")
    doc = fitz.open(str(SVG))
    pix = doc[0].get_pixmap(matrix=fitz.Matrix(scale, scale), alpha=False)
    target.parent.mkdir(parents=True, exist_ok=True)
    pix.save(str(target))
    return pix.width, pix.height


def render_deliverable() -> tuple[str, tuple[int, int]]:
    """Deliverable path: Chromium only; any failure is an error, not a fallback."""
    try:
        size = render_with_chromium(PNG)
    except ImportError as exc:
        raise SystemExit(
            "playwright is not installed (optional dependency): "
            "pip install -r requirements-optional.txt && python -m playwright install chromium"
        ) from exc
    return "chromium", size


def main(argv=None) -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--smoke", action="store_true",
                    help="render the PyMuPDF fallback to preview/ (never to assets/)")
    args = ap.parse_args(argv)

    if not SVG.exists():
        raise SystemExit(f"missing source: {SVG}")
    print(f"SVG   {SVG.relative_to(ROOT)}  {SVG.stat().st_size:,} bytes")

    if args.smoke:
        w, h = render_with_mupdf(PREVIEW)
        print(f"SMOKE {PREVIEW.relative_to(ROOT).as_posix()}  {w}x{h} (not the deliverable)")
        print(f"RENDERER pymupdf-fallback size={w}x{h}")
        print("RESULT: SMOKE OK deliverable_untouched=1")
        return 0

    renderer, (w, h) = render_deliverable()
    print(f"PNG   {PNG.relative_to(ROOT)}  {PNG.stat().st_size:,} bytes  {w}x{h}")
    print(f"RENDERER {renderer} scale={SCALE}")
    print("RESULT: WIREFRAME OK")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
