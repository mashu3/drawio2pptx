"""
Integration tests: rich text and headings (<h1>Heading</h1><p>...</p> preservation).
"""
from __future__ import annotations

import re
import zipfile
from pathlib import Path

import pytest
from lxml import etree

from drawio2pptx import convert
from drawio2pptx.loader import DrawIOLoader


def test_timeline3_richtext_heading_is_preserved(sample_dir: Path, tmp_path: Path) -> None:
    """<h1>Heading</h1><p>... in timeline3.drawio is preserved as 'Heading' after conversion."""
    sample_path = sample_dir / "timeline3.drawio"
    if not sample_path.exists():
        pytest.skip(f"Sample file not found: {sample_path}")

    out_path = tmp_path / "timeline3_richtext_heading.pptx"

    convert(sample_path, out_path)

    with zipfile.ZipFile(out_path) as z:
        slide_xml = z.read("ppt/slides/slide1.xml").decode("utf-8", errors="ignore")

    assert re.search(r"<a:t>Heading</a:t>", slide_xml), (
        "Expected rich-text <h1>Heading</h1> to be preserved"
    )

    assert re.search(
        r"<a:t>Heading</a:t>[\s\S]*?</a:p>[\s\S]*?<a:pPr[\s\S]*?<a:spcAft>\s*<a:spcPts val=\"[1-9]\d*\"",
        slide_xml,
    ) or re.search(
        r"<a:pPr[\s\S]*?<a:spcAft>\s*<a:spcPts val=\"[1-9]\d*\"[\s\S]*?<a:t>Heading</a:t>",
        slide_xml,
    ), "Expected heading paragraph to have non-zero spacing after"

    assert re.search(
        r'name="drawio2pptx:shape:4ec97bd9e5d20128-14"[\s\S]*?<a:normAutofit',
        slide_xml,
    ), "Expected overflow=hidden to map to normAutofit (shrink text to fit)"


@pytest.mark.parametrize("tag", ["span", "font"])
def test_background_color_is_not_the_color_of_the_text(tag):
    reader = DrawIOLoader().shape_reader

    def color(css):
        cell = etree.Element("mxCell", value=f'<{tag} style="{css}">x</{tag}>', style="html=1")
        default = reader.style_extractor.extract_font_color(cell)
        return reader.text_reader.extract_text(cell.get("value"), default, "html=1")[0].runs[0].font_color

    assert color("background-color: #FFFF00") is None
    assert color("background-color: #FFFF00; color: #0000FF") == "0000FF"


@pytest.mark.parametrize("value, style, expected", [
    ("&nbsp; &nbsp;Title", "html=1", "\xa0 \xa0Title"),
    ("&copy; 2024 &#8594; R&D", "rounded=0;html=1;", "\u00a9 2024 \u2192 R&D"),
    ("<b>A&nbsp;B</b>", "html=1", "A\xa0B"),
    ("&nbsp;Title", "rounded=0", "&nbsp;Title"),
])
def test_html_entities_in_labels(value, style, expected):
    paragraphs = DrawIOLoader().shape_reader.text_reader.extract_text(value, None, style)
    assert "".join(run.text for p in paragraphs for run in p.runs) == expected
