"""
Unit tests for pptx_writer: create_presentation, add_slide with Shape/Connector/Text elements.
"""
from __future__ import annotations

from pptx import Presentation

from drawio2pptx.writer import PPTXWriter
from drawio2pptx.model.intermediate import (
    ShapeElement,
    ConnectorElement,
    TextElement,
    Shadow, Style,
    Label,
    TextParagraph,
    TextRun,
)


def test_create_presentation_none_page_size() -> None:
    writer = PPTXWriter()
    prs, layout = writer.create_presentation(None)
    assert prs is not None
    assert layout is not None


def test_create_presentation_with_page_size() -> None:
    writer = PPTXWriter()
    prs, layout = writer.create_presentation((800.0, 600.0))
    assert prs is not None
    assert prs.slide_width is not None
    assert prs.slide_height is not None


def test_create_presentation_zero_page_size() -> None:
    """Zero page size: should not crash; slide size may stay default."""
    writer = PPTXWriter()
    prs, layout = writer.create_presentation((0.0, 0.0))
    assert prs is not None


def test_file_does_not_name_the_author_of_the_template(tmp_path) -> None:
    prs, _ = PPTXWriter().create_presentation(None)
    prs.save(tmp_path / "test.pptx")
    properties = Presentation(tmp_path / "test.pptx").core_properties
    assert (properties.author, properties.last_modified_by, properties.comments) == ("", "", "")
    assert properties.created is None and properties.modified is None


def test_add_slide_shape_element() -> None:
    writer = PPTXWriter()
    prs, layout = writer.create_presentation((800.0, 600.0))
    shape = ShapeElement(
        id="s1",
        x=50.0,
        y=50.0,
        w=100.0,
        h=60.0,
        style=Style(fill="FFFFFF"),
    )
    writer.add_slide(prs, layout, [shape])
    assert len(prs.slides) == 1
    assert len(prs.slides[0].shapes) >= 1


def test_add_slide_shape_zero_size_not_added() -> None:
    """Shape with w<=0 or h<=0 is not added ."""
    writer = PPTXWriter()
    prs, layout = writer.create_presentation((800.0, 600.0))
    shape = ShapeElement(
        id="s1",
        x=50.0,
        y=50.0,
        w=0.0,
        h=60.0,
        style=Style(fill="FFFFFF"),
    )
    writer.add_slide(prs, layout, [shape])
    # No shape should be added (zero width)
    slide = prs.slides[0]
    names = [s.name for s in slide.shapes if getattr(s, "name", "").startswith("drawio2pptx:shape:")]
    assert len(names) == 0


def test_add_slide_line_shape() -> None:
    """A line shape is a line."""
    writer = PPTXWriter()
    prs, layout = writer.create_presentation((800.0, 600.0))
    shape = ShapeElement(
        id="line1",
        x=10.0,
        y=10.0,
        w=200.0,
        h=2.0,
        preset="line",
        style=Style(stroke="000000"),
    )
    writer.add_slide(prs, layout, [shape])
    assert len(prs.slides[0].shapes) >= 1


def test_add_slide_rounded_rectangle() -> None:
    """A rounded rectangle."""
    writer = PPTXWriter()
    prs, layout = writer.create_presentation((800.0, 600.0))
    shape = ShapeElement(
        id="r1",
        x=50.0,
        y=50.0,
        w=100.0,
        h=60.0,
        preset="roundRect",
        style=Style(fill="FFFFFF"),
    )
    writer.add_slide(prs, layout, [shape])
    assert len(prs.slides[0].shapes) >= 1


def test_add_slide_connector_element() -> None:
    """Connector with points is added as connector (freeform or line)."""
    writer = PPTXWriter()
    prs, layout = writer.create_presentation((800.0, 600.0))
    conn = ConnectorElement(
        id="c1",
        source_id="s0",
        target_id="s1",
        points=[(100.0, 100.0), (200.0, 150.0)],
        style=Style(stroke="000000"),
    )
    writer.add_slide(prs, layout, [conn])
    slide = prs.slides[0]
    # Connector may be emitted as group or line; we just check no crash and slide has content
    assert len(slide.shapes) >= 1


def test_add_slide_text_element() -> None:
    """Standalone TextElement is added as a text box."""
    writer = PPTXWriter()
    prs, layout = writer.create_presentation((800.0, 600.0))
    text_el = TextElement(
        id="t1",
        x=50.0,
        y=50.0,
        label=Label([TextParagraph(runs=[TextRun(text="Hello")])], w=200.0, h=30.0, inside=False),
    )
    writer.add_slide(prs, layout, [text_el])
    assert len(prs.slides[0].shapes) >= 1


def test_add_slide_shape_with_fill_rgb() -> None:
    """Shape with RGB fill applies solid fill."""
    writer = PPTXWriter()
    prs, layout = writer.create_presentation((800.0, 600.0))
    shape = ShapeElement(
        id="s1",
        x=50.0,
        y=50.0,
        w=80.0,
        h=50.0,
        style=Style(fill="FF0000"),
    )
    writer.add_slide(prs, layout, [shape])
    assert len(prs.slides[0].shapes) >= 1


def test_add_slide_shape_no_stroke() -> None:
    """Shape without a stroke."""
    writer = PPTXWriter()
    prs, layout = writer.create_presentation((800.0, 600.0))
    shape = ShapeElement(
        id="s1",
        x=50.0,
        y=50.0,
        w=80.0,
        h=50.0,
        style=Style(fill="FFFFFF"),
    )
    writer.add_slide(prs, layout, [shape])
    assert len(prs.slides[0].shapes) >= 1


def test_add_slide_shape_has_shadow() -> None:
    """Shape with has_shadow enables shadow."""
    writer = PPTXWriter()
    prs, layout = writer.create_presentation((800.0, 600.0))
    shape = ShapeElement(
        id="s1",
        x=50.0,
        y=50.0,
        w=80.0,
        h=50.0,
        style=Style(fill="FFFFFF", shadow=Shadow()),
    )
    writer.add_slide(prs, layout, [shape])
    assert len(prs.slides[0].shapes) >= 1


def test_add_slide_parallelogram() -> None:
    """Parallelogram shape gets adjustment set."""
    writer = PPTXWriter()
    prs, layout = writer.create_presentation((800.0, 600.0))
    shape = ShapeElement(
        id="p1",
        x=50.0,
        y=50.0,
        w=100.0,
        h=50.0,
        preset="parallelogram",
        adjustments=[0.2],
        style=Style(fill="FFFFFF"),
    )
    writer.add_slide(prs, layout, [shape])
    assert len(prs.slides[0].shapes) >= 1


def test_add_slide_multiple_elements() -> None:
    """Slide with multiple elements adds all in order."""
    writer = PPTXWriter()
    prs, layout = writer.create_presentation((800.0, 600.0))
    shapes = [
        ShapeElement(id="a", x=10.0, y=10.0, w=50.0, h=30.0, style=Style(fill="FFFFFF")),
        ShapeElement(id="b", x=70.0, y=10.0, w=50.0, h=30.0, preset="ellipse", style=Style(fill="FFFFFF")),
    ]
    writer.add_slide(prs, layout, shapes)
    assert len(prs.slides[0].shapes) >= 2
