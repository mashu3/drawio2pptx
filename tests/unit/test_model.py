"""The intermediate model as JSON."""
import io
import json

import pytest

from drawio2pptx.loader import DrawIOLoader
from drawio2pptx.model import (
    Arrow, ConnectorElement, Label, Page, ShapeElement, Style, TextElement, TextParagraph, TextRun, Transform,
    VectorPart, pages_from_json, pages_to_json,
)
from drawio2pptx.writer import PPTXWriter

PAGES = [
    Page(300.0, 200.0, [
        ShapeElement(
            id="a", w=100.0, h=50.0, preset="can", adjustments=[0.25], transform=Transform(rotation=90.0),
            style=Style(fill="FF0000"), label=Label([TextParagraph([TextRun("日本", bold=True)])], insets=(1, 2, 3, 4)),
        ),
        ShapeElement(id="b", parts=[VectorPart([("M", 0, 0), ("L", 5, 5), ("Z",)], fill="shape-fill")]),
        ConnectorElement(id="c", points=[(0.0, 0.0), (9.5, 3.0)], source_id="a", end_arrow=Arrow("oval", filled=False)),
        TextElement(id="d", x=5.0, label=Label(inside=False)),
    ]),
    Page(),
]


def test_json_keeps_everything():
    assert pages_from_json(pages_to_json(PAGES)) == PAGES


def test_json_leaves_out_defaults():
    data = json.loads(pages_to_json(PAGES))
    assert data["pages"][1] == {}
    assert data["pages"][0]["elements"][2] == {
        "type": "connector", "id": "c", "points": [[0.0, 0.0], [9.5, 3.0]], "source_id": "a",
        "end_arrow": {"type": "oval", "filled": False},
    }


@pytest.mark.parametrize("name", ["sample", "timeline3"])
def test_slides_can_be_written_from_json(sample_dir, name):
    pages = DrawIOLoader().load(sample_dir / f"{name}.drawio")

    def write(pages):
        writer = PPTXWriter()
        presentation, layout = writer.create_presentation()
        for page in pages:
            writer.add_slide(presentation, layout, page.elements)
        presentation.save(io.BytesIO())
        return [slide.part.blob for slide in presentation.slides]

    assert write(pages_from_json(pages_to_json(pages))) == write(pages)
