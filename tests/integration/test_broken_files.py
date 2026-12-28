"""Test module for whole files with values that draw.io does not write"""
import html

import pytest

from drawio2pptx.config import ConversionConfig
from drawio2pptx.converter import create_presentation
from drawio2pptx.logger import ConversionLogger


def _convert(tmp_path, cells: str, attributes: str = ""):
    path = tmp_path / "input.drawio"
    path.write_text(
        f'<mxfile><diagram name="Page"><mxGraphModel {attributes}><root>{cells}</root></mxGraphModel></diagram></mxfile>',
        encoding="utf-8",
    )
    config = ConversionConfig()
    return create_presentation(path, config, ConversionLogger(config=config))


def _box(label: str = "", style: str = "html=1;", parent: str = "1") -> str:
    return (
        f'<mxCell id="a" value="{html.escape(label)}" style="{style}" vertex="1" parent="{parent}">'
        '<mxGeometry x="10" y="10" width="100" height="50" as="geometry"/></mxCell>'
    )


_LAYERS = '<mxCell id="0"/><mxCell id="1" parent="0"/>'


@pytest.mark.parametrize("layers", [
    '<mxCell id="0" parent="1"/><mxCell id="1" parent="0"/>', '<mxCell id="0" parent="0"/><mxCell id="1" parent="0"/>',
])
def test_layers_in_each_other(tmp_path, layers):
    table = "<table><tr><td>b</td></tr></table>"
    cells = layers + _box("a") + _box(table).replace('id="a"', 'id="b"')
    assert len(_convert(tmp_path, cells).slides[0].shapes)


def test_small_pages_get_the_smallest_slide(tmp_path):
    result = _convert(tmp_path, _LAYERS + _box().replace('width="100"', 'width="20"'), 'pageWidth="50" pageHeight="200"')
    assert (result.slide_width, result.slide_height) == (914400, 200 * 9525)
