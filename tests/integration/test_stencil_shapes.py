"""Stencil shapes from draw.io file to PowerPoint."""
import pytest
from pptx import Presentation

from drawio2pptx.config import ConversionConfig
from drawio2pptx.io.drawio_loader import DrawIOLoader
from drawio2pptx.io.pptx_writer import PPTXWriter
from drawio2pptx.logger import ConversionLogger
from drawio2pptx.stencil import library as library_module
from tests.stencil_data import bundle

A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"


@pytest.fixture
def convert(tmp_path, monkeypatch):
    """Convert one vertex and return the slide's shapes."""
    monkeypatch.setattr(library_module, "_bundles", {})
    monkeypatch.setattr(library_module, "_download", lambda url: bundle())
    config = ConversionConfig()
    config.image_cache_dir = str(tmp_path / "cache")

    def run(style, value=""):
        source, target = tmp_path / "in.drawio", tmp_path / "out.pptx"
        source.write_text(
            '<mxfile><diagram><mxGraphModel><root><mxCell id="0"/><mxCell id="1" parent="0"/>'
            f'<mxCell id="v" value="{value}" style="{style}" vertex="1" parent="1">'
            '<mxGeometry x="10" y="20" width="100" height="100" as="geometry"/></mxCell>'
            "</root></mxGraphModel></diagram></mxfile>"
        )
        logger = ConversionLogger(config=config)
        loader = DrawIOLoader(logger=logger, config=config)
        diagram = loader.load_file(source)[0]
        writer = PPTXWriter(logger=logger, config=config)
        presentation, blank = writer.create_presentation(loader.extract_page_size(diagram))
        writer.add_slide(presentation, blank, loader.extract_elements(diagram))
        presentation.save(target)
        run.logger = logger
        return list(Presentation(target).slides[0].shapes)

    return run


def color(shape):
    return shape._element.spPr.find(f"{A}solidFill/{A}srgbClr")


def test_single_part_becomes_one_freeform_with_text(convert):
    (shape,) = convert("shape=mxgraph.test.icons.glyph;fillColor=#0072C6;strokeColor=none;opacity=25", "Name")
    assert shape.name == "drawio2pptx:shape:v"
    assert shape._element.spPr.find(f"{A}custGeom") is not None
    assert color(shape).get("val") == "0072C6"
    assert color(shape).find(f"{A}alpha").get("val") == "25000"
    assert shape.text_frame.text == "Name"


def test_several_parts_become_a_group(convert):
    (group,) = convert("shape=mxgraph.test.icons.two_tone;fillColor=#00FF00")
    assert [color(s).get("val") for s in group.shapes] == ["00FF00", "FF0000"]
    assert (group.left, group.top) == (group.shapes[0].left, group.shapes[0].top)


def test_gradient_is_kept(convert):
    (shape,) = convert("shape=mxgraph.test.icons.glyph;fillColor=#0000FF;gradientColor=#FF0000")
    stops = shape._element.spPr.findall(f"{A}gradFill/{A}gsLst/{A}gs/{A}srgbClr")
    assert [s.get("val") for s in stops] == ["0000FF", "FF0000"]


def test_known_shape_stays_a_native_shape(convert):
    (shape,) = convert("ellipse")
    assert shape._element.spPr.find(f"{A}prstGeom").get("prst") == "ellipse"
