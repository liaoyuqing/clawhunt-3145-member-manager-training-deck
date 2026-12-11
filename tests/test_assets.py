"""Wireframe assets: editable source plus a non-blank PNG preview."""

from __future__ import annotations

import re
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
SVG = ROOT / "assets" / "wireframe-member-profile.svg"
PNG = ROOT / "assets" / "wireframe-member-profile.png"


def test_svg_is_editable_text_with_named_groups():
    text = SVG.read_text(encoding="utf-8")
    assert "<svg" in text
    groups = re.findall(r'<g id="([^"]+)"', text)
    for expected in ("window", "header", "tabs", "panel-basic", "ai-assistant"):
        assert expected in groups, f"missing group {expected}"
    assert len(groups) >= 8
    assert "<style" in text


def test_png_preview_is_high_resolution():
    from PIL import Image

    with Image.open(PNG) as img:
        assert img.size == (3200, 2000)


def test_png_preview_is_not_blank():
    from PIL import Image

    with Image.open(PNG) as img:
        small = img.convert("RGB").resize((80, 50))
        colors = small.getcolors(maxcolors=10000)
    assert colors is not None
    assert len(colors) > 20, "preview looks blank or flat"


def test_wireframe_loads_no_external_resources():
    text = SVG.read_text(encoding="utf-8")
    assert not re.search(r'(?:href|src)\s*=\s*["\']https?://', text)
    assert "url(http" not in text
