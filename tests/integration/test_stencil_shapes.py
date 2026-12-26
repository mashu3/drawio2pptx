"""Stencil shapes from draw.io file to PowerPoint."""
import pytest
from pptx import Presentation

from drawio2pptx.config import ConversionConfig
from drawio2pptx.loader import DrawIOLoader
from drawio2pptx.writer import PPTXWriter
from drawio2pptx.logger import ConversionLogger
from drawio2pptx.stencil import library as library_module
from tests.spec_tools import SPEC
from tests.stencil_data import bundle

A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"


def download(url):
    if "/shapes/" not in url:
        return bundle()
    if url.endswith("/mxElectrical.js"):
        return (SPEC / "shapes" / "mxElectrical.js").read_bytes()
    raise OSError("offline")


@pytest.fixture
def convert(tmp_path, monkeypatch):
    """Convert one vertex and return the slide's shapes."""
    monkeypatch.setattr(library_module, "_bundles", {})
    monkeypatch.setattr(library_module, "_scripts", {})
    monkeypatch.setattr(library_module, "_download", download)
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
        page = loader.load(source)[0]
        writer = PPTXWriter(logger=logger, config=config)
        presentation, blank = writer.create_presentation((page.width, page.height))
        writer.add_slide(presentation, blank, page.elements)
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
    assert [stops[0].get("val"), stops[-1].get("val")] == ["0000FF", "FF0000"]
    # PowerPoint would make the middle brighter than draw.io does
    assert "800080" in [stop.get("val") for stop in stops]


def test_known_shape_stays_a_native_shape(convert):
    (shape,) = convert("ellipse")
    assert shape._element.spPr.find(f"{A}prstGeom").get("prst") == "ellipse"


@pytest.mark.parametrize("style, message", [
    ("shape=mxgraph.test.icons.unknown", "Unsupported shape 'mxgraph.test.icons.unknown' was drawn as a rectangle"),
    ("shape=mxgraph.aws4.resourceIcon;resIcon=mxgraph.test.none", "Unknown icon 'mxgraph.test.none' was left out"),
    ("shape=mxgraph.electrical.test.endless",
     "The shape 'mxgraph.electrical.test.endless' could not be drawn: too many steps"),
])
def test_unsupported_shape_is_reported(convert, style, message):
    convert(style)
    assert [(w.element_id, w.message) for w in convert.logger.get_warnings()] == [("v", message)]


def test_text_of_a_stencil_is_kept(convert):
    (group,) = convert("shape=mxgraph.test.icons.labelled")
    assert [shape.text_frame.text for shape in group.shapes if shape.has_text_frame and shape.text_frame.text]
    assert not convert.logger.get_warnings()


def test_missing_script_is_reported_once(convert):
    convert("shape=mxgraph.floorplan.wall")
    assert [w.message for w in convert.logger.get_warnings()] == [
        "Could not load the draw.io shapes 'mxFloorplan': offline",
        "Unsupported shape 'mxgraph.floorplan.wall' was drawn as a rectangle",
    ]


@pytest.mark.parametrize("style", [
    "", "rounded=1", "text;html=1", "swimlane", "group", "shape=mxgraph.test.icons.glyph", "ellipse",
    "triangle", "shape=actor", "shape=umlActor", "shape=note", "shape=folder",
])
def test_supported_shape_is_not_reported(convert, style):
    convert(style)
    assert convert.logger.get_warnings() == []


def test_group_is_invisible_unless_colored(convert):
    (shape,) = convert("group")
    properties = shape._element.spPr
    assert properties.find(f"{A}noFill") is not None
    assert properties.find(f"{A}ln/{A}noFill") is not None

    (shape,) = convert("group;fillColor=#FF0000;strokeColor=#00FF00")
    assert color(shape).get("val") == "FF0000"
    assert shape._element.spPr.find(f"{A}ln/{A}solidFill/{A}srgbClr").get("val") == "00FF00"


def test_fill_none_is_transparent(convert):
    (shape,) = convert("rounded=0;fillColor=none")
    assert shape._element.spPr.find(f"{A}noFill") is not None


def test_name_with_a_dot(convert):
    (shape,) = convert("shape=mxgraph.test.icons.example.org;")
    assert shape._element.spPr.find(f"{A}custGeom") is not None
    assert not convert.logger.get_warnings()


def test_kubernetes_icon_has_a_frame_a_glyph_and_a_caption(convert):
    icon = "shape=mxgraph.kubernetes.icon2;prIcon=svc;fillColor=#2875E2;strokeColor=#ffffff;"
    parts = list(convert(icon)[0].shapes)
    assert [str(part.fill.fore_color.rgb) for part in parts] == ["FFFFFF", "2875E2", "FFFFFF"]
    assert convert(icon + "kubernetesLabel=1;")[-1].text_frame.text == "svc"
    assert not convert.logger.get_warnings()


def test_kubernetes_control_plane_has_two_lines(convert):
    shapes = convert("shape=mxgraph.kubernetes.icon2;prIcon=control_plane;kubernetesLabel=1;")
    assert shapes[-1].text_frame.text == "control\nplane"
