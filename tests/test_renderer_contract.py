"""The wireframe renderer contract: what produces the deliverable and what may not.

The deliverable PNG is 3200x2000 and comes only from headless Chromium at
device_scale_factor 2.0 over an SVG with viewBox 1600x1000. The PyMuPDF path is
a smoke test that must never write into assets/.
"""

from __future__ import annotations

import inspect
import re

import pytest

import render_wireframe as R

SVG = R.SVG
PNG = R.PNG


def test_deliverable_png_is_3200x2000():
    from PIL import Image

    with Image.open(PNG) as img:
        assert img.size == (3200, 2000)


def test_svg_viewbox_is_1600x1000():
    text = SVG.read_text(encoding="utf-8")
    m = re.search(r"viewBox=\"0 0 (\d+) (\d+)\"", text)
    assert m, "SVG must declare an explicit viewBox"
    assert (int(m.group(1)), int(m.group(2))) == (1600, 1000)


def test_chromium_path_uses_scale_2():
    assert R.SCALE == 2.0
    assert R.WIDTH == 1600 and R.HEIGHT == 1000
    src = inspect.getsource(R.render_with_chromium)
    assert "device_scale_factor=SCALE" in src
    with pytest.raises(R.RendererContractError):
        R.render_with_chromium(target=PNG, scale=1.0)


def test_mupdf_fallback_cannot_overwrite_deliverable():
    before = PNG.read_bytes()
    with pytest.raises(R.RendererContractError):
        R.render_with_mupdf(PNG)
    assert PNG.read_bytes() == before, "fallback must not touch the deliverable"
    assert R.PREVIEW.parent.name == "preview"
    assert R.PREVIEW.resolve() != PNG.resolve()


def test_fallback_smoke_bitmap_differs_from_deliverable(tmp_path):
    """The fallback renders at 1x, so its bitmap is not the deliverable size."""
    assert R.SMOKE_SCALE != R.SCALE
    with pytest.raises(R.RendererContractError):
        R.render_with_mupdf(tmp_path / "x.png", scale=R.SCALE)
    out = tmp_path / "smoke.png"
    size = R.render_with_mupdf(out, scale=R.SMOKE_SCALE)
    assert size == (R.WIDTH, R.HEIGHT)
    assert size != R.DELIVERABLE_SIZE


def test_deliverable_keeps_stylesheet_colours():
    """A render without the SVG <style> (the fallback) has far fewer colours."""
    assert R.distinct_colors(PNG) >= R.MIN_DISTINCT_COLORS
