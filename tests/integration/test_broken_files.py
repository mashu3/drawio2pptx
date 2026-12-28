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


@pytest.mark.parametrize("label", [
    f'<ol start="{"9" * 5000}"><li>a</li></ol>', '<ol start="99999999"><li value="0">a</li></ol>', '<ol start="²"><li>a</li></ol>',
    f'<p style="margin:{"9" * 5000}px;line-height:{"9" * 5000}">a</p>', '<p style="margin:99999px;line-height:9999">a</p>',
    f'<table border="{"9" * 5000}" cellpadding="99999999"><tr><td colspan="{"9" * 5000}">a</td></tr></table>',
    f'<b style="font-weight:{"9" * 5000};letter-spacing:{"9" * 5000}px">a</b>', '<table width="nan%"><tr><td>a</td></tr></table>',
])
def test_numbers_stay_in_the_ranges_of_powerpoint(tmp_path, label):
    slide = _convert(tmp_path, _LAYERS + _box(label)).slides[0]
    ranges = {"startAt": (1, 32767), "marL": (0, 51206400), "cx": (0, 2 ** 31 - 1), "cy": (0, 2 ** 31 - 1)}
    elements = list(slide._element.iter())
    assert any(element.text == "a" for element in elements)
    for element in elements:
        for name, value in element.attrib.items():
            low, high = (0, 13200000) if element.tag.endswith("spcPct") else ranges.get(name, (-(10 ** 12), 10 ** 12))
            assert not value.lstrip("-").isdigit() or low <= int(value) <= high, (element.tag, name, value)


def test_lines_with_a_negative_width(tmp_path):
    slide = _convert(tmp_path, _LAYERS + _box("", "shape=umlActor;strokeWidth=-1;")).slides[0]
    assert not [line for line in slide._element.iter("{*}ln") if line.get("w", "0").startswith("-")]


def test_page_numbers_with_too_many_digits_stay_text(tmp_path):
    label = f"%pagecount+{'9' * 5000}%"
    cells = f'{_LAYERS}<object id="a" label="{label}" placeholders="1">{_box()}</object>'
    assert _convert(tmp_path, cells).slides[0].shapes[0].text_frame.text == label
