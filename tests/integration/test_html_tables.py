"""Tables in labels in the finished presentation."""
from html import escape
from pathlib import Path

import pytest
from pptx import Presentation

from drawio2pptx import convert

TABLE = "<table><tr><td>a</td><td>b</td></tr><tr><td>c</td><td>d</td></tr></table>"


@pytest.mark.parametrize("style", ["", "flipH=1;", "flipV=1;", "flipH=1;flipV=1;"])
def test_cells_are_not_mirrored_with_their_shape(tmp_path: Path, style: str) -> None:
    source, target = tmp_path / "in.drawio", tmp_path / "out.pptx"
    source.write_text(
        '<mxGraphModel><root><mxCell id="0"/><mxCell id="1" parent="0"/>'
        f'<mxCell id="t" value="{escape(TABLE)}" style="html=1;align=left;verticalAlign=top;{style}" vertex="1" '
        'parent="1"><mxGeometry x="10" y="10" width="200" height="100" as="geometry"/></mxCell></root></mxGraphModel>',
        encoding="utf-8",
    )
    convert(source, target)
    (group,) = Presentation(str(target)).slides[0].shapes
    a, b, c, d = (
        next(shape for shape in group.shapes if shape.has_text_frame and shape.text_frame.text == name)
        for name in "abcd"
    )
    assert a.left == c.left < b.left == d.left < group.left + group.width / 2
    assert a.top == b.top < c.top == d.top < group.top + group.height / 2
