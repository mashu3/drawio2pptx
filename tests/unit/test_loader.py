"""
Unit tests for the loader.
"""
from __future__ import annotations

import base64
import html
import zlib
from pathlib import Path
from urllib.parse import quote

import pytest
from lxml import etree as ET

from drawio2pptx.geom.perimeter import Outline, Rect
from drawio2pptx.geom.polyline import label_normal, point_along
from drawio2pptx.loader import DrawIOLoader
from drawio2pptx.loader.color import ColorParser
from drawio2pptx.loader.connectors import _get_label_end, _move_label_off_shape, read_connector_points
from drawio2pptx.loader.geometry import extract_page_size, get_draw_order, parse_geometry
from drawio2pptx.loader.pages import read_pages
from drawio2pptx.loader.shapes import build_transform
from drawio2pptx.loader.style import StyleExtractor
from drawio2pptx.logger import ConversionLogger
from drawio2pptx.model.intermediate import Arrow, Shadow, Style


# ---- ColorParser ----
def test_color_parser_none_empty() -> None:
    assert ColorParser.parse(None) is None
    assert ColorParser.parse("") is None


def test_color_parser_none_keyword() -> None:
    assert ColorParser.parse("none") is None
    assert ColorParser.parse("None") is None


def test_color_parser_light_dark() -> None:
    """light-dark(light_color, dark_color) uses first (light) color."""
    rgb = ColorParser.parse("light-dark(#ff0000, #00ff00)")
    assert rgb == "FF0000"


def test_color_parser_hex_6() -> None:
    rgb = ColorParser.parse("#FF00FF")
    assert rgb == "FF00FF"


def test_color_parser_hex_3() -> None:
    rgb = ColorParser.parse("#f0f")
    assert rgb == "FF00FF"


def test_color_parser_rgb() -> None:
    rgb = ColorParser.parse("rgb(10, 20, 30)")
    assert rgb == "0A141E"


def test_color_parser_invalid_returns_none() -> None:
    assert ColorParser.parse("notacolor") is None
    assert ColorParser.parse("#gggggg") is None
    assert ColorParser.parse("rgb(1,2)") is None


# ---- StyleExtractor ----
def _cell(attrib: dict, tag: str = "mxCell") -> ET.Element:
    el = ET.Element(tag)
    for k, v in attrib.items():
        el.set(k, str(v))
    return el


def test_style_extractor_extract_style_value() -> None:
    ext = StyleExtractor()
    assert ext.extract_style_value("fillColor=#ff0000;strokeColor=#00ff00", "fillColor") == "#ff0000"
    assert ext.extract_style_value("fillColor=#ff0000", "strokeColor") is None
    assert ext.extract_style_value("", "fillColor") is None


def test_style_extractor_extract_style_float() -> None:
    ext = StyleExtractor()
    assert ext.extract_style_float("fontSize=12;width=100", "fontSize") == 12.0
    assert ext.extract_style_float("fontSize=12", "fontSize", default=10.0) == 12.0
    assert ext.extract_style_float("x=abc", "x", default=5.0) == 5.0


def test_style_extractor_parse_font_style() -> None:
    ext = StyleExtractor()
    r = ext._parse_font_style("1")  # bold
    assert r["bold"] is True and r["italic"] is False
    r = ext._parse_font_style("2")  # italic
    assert r["italic"] is True
    r = ext._parse_font_style("4")  # underline
    assert r["underline"] is True
    r = ext._parse_font_style("0")
    assert r["bold"] is False and r["italic"] is False


def test_style_extractor_is_text_style() -> None:
    ext = StyleExtractor()
    assert ext.is_text_style("text;html=1") is True
    assert ext.is_text_style("shape=text;fillColor=#fff") is True
    assert ext.is_text_style("ellipse;fillColor=#fff") is False


def test_style_extractor_extract_fill_color_attr() -> None:
    ext = StyleExtractor()
    cell = _cell({"fillColor": "#ff0000"})
    assert ext.extract_fill_color(cell) is not None
    cell = _cell({"fillColor": "default"})
    assert ext.extract_fill_color(cell) == "FFFFFF"
    cell = _cell({"fillColor": "none"})
    assert ext.extract_fill_color(cell) is None


def test_style_extractor_extract_fill_color_style() -> None:
    ext = StyleExtractor()
    cell = _cell({"style": "fillColor=#00ff00;strokeColor=#0000ff"})
    rgb = ext.extract_fill_color(cell)
    assert rgb == "00FF00"


def test_style_extractor_extract_fill_color_vertex_default() -> None:
    ext = StyleExtractor()
    cell = _cell({"vertex": "1"}, tag="mxCell")
    assert ext.extract_fill_color(cell) == "FFFFFF"


def test_style_extractor_extract_gradient_color() -> None:
    ext = StyleExtractor()
    cell = _cell({"style": "gradientColor=#ff0000"})
    assert ext.extract_gradient_color(cell) is not None
    cell = _cell({"style": "gradientColor=default"})
    assert ext.extract_gradient_color(cell) == "E0E0E0"
    cell = _cell({"style": "gradientColor=none"})
    assert ext.extract_gradient_color(cell) is None


def test_style_extractor_extract_gradient_direction() -> None:
    ext = StyleExtractor()
    cell = _cell({"style": "gradientDirection=north"})
    assert ext.extract_gradient_direction(cell) == "north"
    cell = _cell({})
    assert ext.extract_gradient_direction(cell) is None


def test_style_extractor_extract_swimlane_fill_color() -> None:
    ext = StyleExtractor()
    cell = _cell({"style": "swimlaneFillColor=#eeeeee"})
    assert ext.extract_swimlane_fill_color(cell) == "EEEEEE"
    cell = _cell({"style": "swimlaneFillColor=none"})
    assert ext.extract_swimlane_fill_color(cell) is None


def test_style_extractor_extract_stroke_color() -> None:
    ext = StyleExtractor()
    cell = _cell({"style": "strokeColor=#000000"})
    assert ext.extract_stroke_color(cell) is not None
    cell = _cell({})
    assert ext.extract_stroke_color(cell) == "000000"


def test_style_extractor_extract_no_stroke() -> None:
    ext = StyleExtractor()
    cell = _cell({"style": "strokeColor=none"})
    assert ext.extract_no_stroke(cell) is True
    cell = _cell({"strokeColor": "none"})
    assert ext.extract_no_stroke(cell) is True
    cell = _cell({"style": "strokeColor=#000"})
    assert ext.extract_no_stroke(cell) is False


def test_style_extractor_extract_font_color_from_style() -> None:
    ext = StyleExtractor()
    cell = _cell({"style": "fontColor=#123456"})
    assert ext.extract_font_color(cell) is not None


def test_style_extractor_extract_label_background_color() -> None:
    ext = StyleExtractor()
    cell = _cell({"style": "labelBackgroundColor=#ffff00"})
    assert ext.extract_label_background_color(cell) is not None
    cell = _cell({"style": "labelBackgroundColor=#ff0000"})
    assert ext.extract_label_background_color(cell) is not None


def test_style_extractor_extract_shadow() -> None:
    ext = StyleExtractor()
    cell = _cell({"style": "shadow=1"})
    assert ext.extract_shadow(cell, ET.Element("root")) == Shadow()
    cell = _cell({"style": "shadow=0"})
    assert ext.extract_shadow(cell, ET.Element("root")) is None
    root = ET.Element("root")
    root.set("shadow", "1")
    assert ext.extract_shadow(_cell({}), root) == Shadow()


def test_style_extractor_extract_shape_type_swimlane() -> None:
    ext = StyleExtractor()
    cell = _cell({"style": "shape=swimlane"})
    assert ext.extract_shape_type(cell) == "swimlane"


def test_style_extractor_extract_shape_type_process_predefined() -> None:
    ext = StyleExtractor()
    cell = _cell({"style": "shape=process;backgroundOutline=1"})
    assert ext.extract_shape_type(cell) == "predefinedprocess"
    cell = _cell({"style": "shape=process;size=10"})
    assert ext.extract_shape_type(cell) == "predefinedprocess"


def test_style_extractor_extract_shape_type_map() -> None:
    ext = StyleExtractor()
    cell = _cell({"style": "shape=ellipse"})
    assert ext.extract_shape_type(cell) == "ellipse"
    cell = _cell({"style": "shape=mxgraph.flowchart.document"})
    assert ext.extract_shape_type(cell) == "document"


def test_style_extractor_extract_shape_type_first_part() -> None:
    ext = StyleExtractor()
    cell = _cell({"style": "ellipse;fillColor=#fff"})
    assert ext.extract_shape_type(cell) == "ellipse"
    cell = _cell({"style": "rhombus;fillColor=#fff"})
    assert ext.extract_shape_type(cell) == "rhombus"


def test_style_extractor_extract_shape_type_default_rectangle() -> None:
    ext = StyleExtractor()
    cell = _cell({})
    assert ext.extract_shape_type(cell) == "rectangle"


# ---- DrawIOLoader load_file ----
def test_loader_load_file_diagram_with_mxgraph(tmp_path: Path) -> None:
    """load_file returns list of mxGraphModel when file has <diagram> with inner XML."""
    drawio = tmp_path / "test.drawio"
    drawio.write_text("""<?xml version="1.0"?>
<mxfile>
  <diagram name="Page-1">
    <mxGraphModel dx="800" dy="600">
      <root><mxCell id="0"/><mxCell id="1" parent="0"/></root>
    </mxGraphModel>
  </diagram>
</mxfile>""", encoding="utf-8")
    diagrams = [page.model for page in read_pages(drawio)]
    assert len(diagrams) == 1
    root = diagrams[0]
    assert root.tag.endswith("mxGraphModel") or root.tag == "mxGraphModel"
    assert len(root.findall(".//mxCell")) >= 1


def test_loader_load_file_diagram_empty_inner_uses_fallback(tmp_path: Path) -> None:
    """When diagram has no inner content, loader uses mxGraphModel from root if present."""
    drawio = tmp_path / "test.drawio"
    drawio.write_text("""<?xml version="1.0"?>
<mxfile>
  <diagram name="Page-1"></diagram>
  <mxGraphModel><root><mxCell id="0"/></root></mxGraphModel>
</mxfile>""", encoding="utf-8")
    diagrams = [page.model for page in read_pages(drawio)]
    assert len(diagrams) >= 1


# ---- DrawIOLoader extract_page_size ----
def test_loader_extract_page_size() -> None:
    root = ET.Element("mxGraphModel")
    root.set("pageWidth", "800")
    root.set("pageHeight", "600")
    w, h = extract_page_size(root)
    assert w == 800.0 and h == 600.0


def test_loader_extract_page_size_with_scale() -> None:
    root = ET.Element("mxGraphModel")
    root.set("pageWidth", "400")
    root.set("pageHeight", "300")
    root.set("pageScale", "2")
    w, h = extract_page_size(root)
    assert w == 800.0 and h == 600.0


def test_loader_extract_page_size_missing_returns_none() -> None:
    root = ET.Element("mxGraphModel")
    w, h = extract_page_size(root)
    assert w is None and h is None


def test_loader_extract_page_size_invalid_scale_defaults_to_one() -> None:
    root = ET.Element("mxGraphModel")
    root.set("pageWidth", "100")
    root.set("pageHeight", "100")
    root.set("pageScale", "x")
    w, h = extract_page_size(root)
    assert w == 100.0 and h == 100.0


# ---- DrawIOLoader shape extraction helpers (refactored for unit testing) ----
def _mx_cell_with_geometry(
    x: float = 0, y: float = 0, width: float = 100, height: float = 50,
    cell_id: str = "cell1", parent: str = "1", value: str = "", style: str = ""
) -> ET.Element:
    """Build an mxCell with mxGeometry child."""
    cell = ET.Element("mxCell")
    cell.set("id", cell_id)
    cell.set("parent", parent)
    if value:
        cell.set("value", value)
    if style:
        cell.set("style", style)
    geo = ET.SubElement(cell, "mxGeometry")
    geo.set("x", str(x))
    geo.set("y", str(y))
    geo.set("width", str(width))
    geo.set("height", str(height))
    geo.set("as", "geometry")
    return cell


def test_parse_geometry() -> None:
    """parse_geometry returns (x, y, w, h) or None."""
    cell = _mx_cell_with_geometry(10, 20, 80, 40)
    rect = parse_geometry(cell)
    assert rect == (10.0, 20.0, 80.0, 40.0)

    cell_no_geo = ET.Element("mxCell")
    cell_no_geo.set("id", "x")
    assert parse_geometry(cell_no_geo) is None

    cell_bad = _mx_cell_with_geometry(0, 0, 100, 50)
    cell_bad.find("mxGeometry").set("width", "abc")
    assert parse_geometry(cell_bad) is None


@pytest.mark.parametrize("parent, geometry, expected", [
    ("1", {"x": "5", "y": "10"}, (5, 10)),
    ("group", {"x": "10", "y": "20"}, (110, 220)),
    # Relative: fractions of the size of the parent plus an offset in px
    ("group", {"x": "0.5", "y": "1", "relative": "1"}, (140, 293)),
    ("inner", {"x": "0.5", "relative": "1"}, (150, 263)),
    # The header of a swimlane does not move what overlaps it
    ("lane", {"x": "10", "y": "-5"}, (10, -5)),
])
def test_position_of_a_shape_in_its_parent(parent, geometry, expected) -> None:
    root = ET.fromstring("""<mxGraphModel><root><mxCell id="0"/><mxCell id="1" parent="0"/>
      <mxCell id="group" parent="1" vertex="1"><mxGeometry x="100" y="200" width="100" height="100"/></mxCell>
      <mxCell id="inner" parent="group" vertex="1">
        <mxGeometry x="0.2" y="0.7" width="80" height="20" relative="1"/></mxCell>
      <mxCell id="lane" parent="1" vertex="1" style="swimlane;startSize=30;">
        <mxGeometry width="200" height="200"/></mxCell>
    </root></mxGraphModel>""")
    cell = ET.SubElement(root.find("root"), "mxCell", id="a", parent=parent, vertex="1")
    child = ET.SubElement(cell, "mxGeometry", {**geometry, "width": "20", "height": "20"})
    if geometry.get("relative"):
        ET.SubElement(child, "mxPoint", {"x": "-10", "y": "-7", "as": "offset"})
    shape, _ = DrawIOLoader().shape_reader.read(cell, root)
    assert (shape.x, shape.y) == pytest.approx(expected)


def testbuild_transform_default() -> None:
    """build_transform returns no rotation and no flip by default."""
    t = build_transform({}, "rectangle")
    assert t.rotation == 0.0 and t.flip_h is False and t.flip_v is False


def testbuild_transform_rotation_flip() -> None:
    """build_transform reads rotation, flipH, flipV from style."""
    t = build_transform({"rotation": "90", "flipH": "1", "flipV": "1"}, "rectangle")
    assert t.rotation == 90.0 and t.flip_h is True and t.flip_v is True


def testbuild_transform_arrow_direction() -> None:
    """build_transform folds arrow direction into rotation for right_arrow."""
    t = build_transform({"direction": "north"}, "right_arrow")
    assert t.rotation == 270.0 and t.flip_h is False and t.flip_v is False
    t2 = build_transform({"direction": "south", "flipV": "1"}, "right_arrow")
    assert t2.rotation == 270.0  # 90 + 180


def test_extract_word_wrap() -> None:
    """wrap -> True, nowrap/unspecified -> False."""
    assert StyleExtractor().extract_word_wrap("whiteSpace=wrap") is True
    assert StyleExtractor().extract_word_wrap("whiteSpace=nowrap") is False
    assert StyleExtractor().extract_word_wrap("whiteSpace=foo") is False
    assert StyleExtractor().extract_word_wrap("") is False
    assert StyleExtractor().extract_word_wrap("fillColor=#fff") is False


def test_read_shape_returns_none_when_no_geometry() -> None:
    """read returns None when cell has no mxGeometry."""
    loader = DrawIOLoader()
    cell = ET.Element("mxCell")
    cell.set("id", "c1")
    cell.set("parent", "1")
    root = ET.Element("root")
    assert loader.shape_reader.read(cell, root) is None


def test_read_shape_returns_shape_with_minimal_cell() -> None:
    """read returns ShapeElement with geometry and style from minimal mxCell."""
    loader = DrawIOLoader()
    cell = _mx_cell_with_geometry(20, 30, 100, 60, value="Hello", style="rounded=1;fillColor=#ffffff")
    root = ET.Element("root")
    shape, _ = loader.shape_reader.read(cell, root)
    assert shape is not None
    assert shape.x == 20.0 and shape.y == 30.0 and shape.w == 100.0 and shape.h == 60.0
    assert shape.preset == "roundRect"
    assert shape.label.paragraphs[0].runs[0].text == "Hello"


# ---- DrawIOLoader connector extraction helpers ----
def read_edge(style: str, model: str = "<mxGraphModel/>"):
    cell = ET.fromstring(
        f'<mxCell id="e" edge="1" style="{style}"><mxGeometry relative="1" as="geometry">'
        '<mxPoint as="sourcePoint"/><mxPoint x="50" y="50" as="targetPoint"/></mxGeometry></mxCell>'
    )
    return DrawIOLoader().connector_reader.read(cell, ET.fromstring(model), {})[0]


@pytest.mark.parametrize("style, curved", [
    ("", False), ("edgeStyle=orthogonalEdgeStyle", False), ("edgeStyle=orthogonalEdgeStyle;curved=1", True),
    ("curved=1", True), ("edgeStyle=curved", True),
])
def test_curved_connectors(style, curved) -> None:
    assert read_edge(style).curved is curved


def test_style_of_a_connector() -> None:
    connector = read_edge(
        "strokeColor=#0000FF;strokeWidth=2;dashed=1;startArrow=oval;startFill=0;startSize=8;endArrow=block;shadow=1"
    )
    assert connector.style == Style(stroke="0000FF", stroke_width=2.0, dash="dashed", shadow=Shadow())
    assert connector.start_arrow == Arrow("oval", filled=False, size=8.0)
    assert connector.end_arrow == Arrow("block")


def test_default_end_arrow() -> None:
    """The setting of the page is only about the buttons that draw.io shows next to a shape."""
    assert read_edge("").end_arrow == Arrow("classic")
    assert read_edge("", '<mxGraphModel arrows="0"/>').end_arrow == Arrow("classic")
    assert read_edge("endArrow=none").end_arrow is None


def testread_connector_points_empty() -> None:
    """read_connector_points returns empty lists when no mxGeometry."""
    cell = ET.Element("mxCell")
    cell.set("id", "e1")
    root = ET.Element("root")
    points_raw, source_pt, target_pt = read_connector_points(cell, root)
    assert points_raw == [] and source_pt is None and target_pt is None


def testread_connector_points_with_array_points() -> None:
    """read_connector_points parses Array[@as='points'] waypoints."""
    root = ET.fromstring("""<root>
      <mxCell id="e1" parent="1">
        <mxGeometry>
          <Array as="points">
            <mxPoint x="50" y="20"/>
            <mxPoint x="100" y="80"/>
          </Array>
        </mxGeometry>
      </mxCell>
    </root>""")
    cell = root.find(".//mxCell")
    points_raw, source_pt, target_pt = read_connector_points(cell, root)
    assert len(points_raw) == 2
    assert points_raw[0] == (50.0, 20.0) and points_raw[1] == (100.0, 80.0)
    assert source_pt is None and target_pt is None


def test_extract_connector_keeps_floating_source_target_points() -> None:
    """Standalone edge with sourcePoint/targetPoint must stay floating (no inferred shape attachment)."""
    root = ET.fromstring("""<mxGraphModel arrows="1"><root><mxCell id="0"/><mxCell id="1" parent="0"/></root></mxGraphModel>""")
    cell = ET.Element("mxCell")
    cell.set("id", "e1")
    cell.set("edge", "1")
    cell.set("parent", "1")
    cell.set("style", "edgeStyle=none;strokeWidth=3;")
    geo = ET.SubElement(cell, "mxGeometry")
    ET.SubElement(geo, "mxPoint", {"x": "100", "y": "200", "as": "sourcePoint"})
    ET.SubElement(geo, "mxPoint", {"x": "100", "y": "50", "as": "targetPoint"})
    shapes_dict = {
        "s1": Outline(Rect(90.0, 190.0, 20.0, 20.0)),
        "t1": Outline(Rect(90.0, 40.0, 20.0, 20.0)),
    }

    connector, labels = DrawIOLoader().connector_reader.read(cell, root, shapes_dict)

    assert labels == []
    assert connector is not None
    assert connector.source_id is None
    assert connector.target_id is None
    assert connector.points == [(100.0, 200.0), (100.0, 50.0)]


# ---- DrawIOLoader edge labels ----
def test_get_label_end() -> None:
    """A label can belong to one end of its connector."""
    cell = ET.Element("mxCell")
    geo = ET.SubElement(cell, "mxGeometry")
    geo.set("relative", "1")
    geo.set("x", "-0.8")
    assert _get_label_end(cell, "left") == "start"
    geo.set("x", "0.8")
    assert _get_label_end(cell, "right") == "end"
    assert _get_label_end(cell, "") is None


# ---- StyleExtractor helpers ----
def test_style_extractor_get_attr_or_style_value() -> None:
    """_get_attr_or_style_value returns attribute or value from style string."""
    ext = StyleExtractor()
    cell = _cell({"fillColor": "#ff0000"})
    assert ext._get_attr_or_style_value(cell, "fillColor") == "#ff0000"
    cell2 = _cell({"style": "fillColor=#00ff00"})
    assert ext._get_attr_or_style_value(cell2, "fillColor") == "#00ff00"
    assert ext._get_attr_or_style_value(cell2, "strokeColor") is None


def test_style_extractor_parse_color_value() -> None:
    """_parse_color_value returns the default, None, or RRGGBB."""
    ext = StyleExtractor()
    assert ext._parse_color_value("default", default="FFFFFF") == "FFFFFF"
    assert ext._parse_color_value("none") is None
    assert ext._parse_color_value(None) is None
    rgb = ext._parse_color_value("#0000ff")
    assert rgb == "0000FF"


# ---- DrawIOLoader cell index / polyline / label helpers ----
def testget_draw_order() -> None:
    """get_draw_order returns cells and z-order."""
    root = ET.fromstring("""<mxGraphModel>
      <root><mxCell id="0"/><mxCell id="1" parent="0"/><mxCell id="v1" parent="1" vertex="1"/><mxCell id="e1" parent="1" edge="1"/></root>
    </mxGraphModel>""")
    cells, cell_order = get_draw_order(root)
    assert len(cells) == 4
    assert cell_order == {"v1": 0, "e1": 1}


def test_point_along() -> None:
    points = [(0.0, 0.0), (10.0, 0.0), (10.0, 10.0)]
    assert point_along(points, 0.0) == ((0.0, 0.0), (10.0, 0.0))
    assert point_along(points, 0.5)[0] == (10.0, 0.0)
    assert point_along(points, 0.75) == ((10.0, 5.0), (0.0, 10.0))
    assert point_along(points, 1.0)[0] == (10.0, 10.0)


def test_label_normal() -> None:
    assert label_normal((1.0, 0.0), orthogonal=True) == (0.0, -1.0)
    assert label_normal((0.0, 1.0), orthogonal=True) == (1.0, 0.0)
    assert label_normal((3.0, 4.0), orthogonal=False) == pytest.approx((-0.8, 0.6))


def test_label_moves_off_a_shape() -> None:
    shape = Rect(100.0, 100.0, 50.0, 30.0)
    assert _move_label_off_shape(110.0, 105.0, 20.0, 10.0, shape, push_to_right=True)[0] == 155.0
    assert _move_label_off_shape(80.0, 105.0, 40.0, 10.0, shape, push_to_right=False)[0] == 55.0


# ---- new lines in labels ----
@pytest.mark.parametrize("style, label, lines", [
    ("html=1;", "one\ntwo", ["one", "two"]),
    ("", "one\r\n\ntwo", ["one", "", "two"]),
    ("html=1;", "<b>one</b>\ntwo", ["one", "two"]),
    ("html=1;nl2Br=0;", "<b>one</b>\ntwo", ["one two"]),
])
def test_new_lines_in_labels_become_paragraphs(style, label, lines):
    paragraphs = DrawIOLoader().shape_reader.text_reader.extract_text(label, None, style)
    assert ["".join(run.text for run in p.runs) for p in paragraphs] == lines


# ---- pages stored as text ----
PAGE = '<mxGraphModel><root><mxCell id="0"/><mxCell id="a" value="&lt;b&gt;日本 100%&lt;/b&gt;" vertex="1" parent="0"/></root></mxGraphModel>'


def compress(page: str) -> str:
    deflate = zlib.compressobj(9, zlib.DEFLATED, -15)
    return base64.b64encode(deflate.compress(quote(page, safe="").encode()) + deflate.flush()).decode()


@pytest.mark.parametrize("content", [PAGE, html.escape(PAGE), html.escape(html.escape(PAGE)), compress(PAGE)])
def test_load_file_reads_every_page_encoding(tmp_path, content) -> None:
    path = tmp_path / "page.drawio"
    path.write_text(f"<mxfile><diagram>{content}</diagram></mxfile>", encoding="utf-8")
    ((page, _),) = read_pages(path)
    assert page.find(".//mxCell[@id='a']").get("value") == "<b>日本 100%</b>"


def test_unreadable_page_is_reported_and_left_empty(tmp_path, caplog) -> None:
    path = tmp_path / "page.drawio"
    path.write_text(f'<mxfile><diagram name="Bad">broken!</diagram><diagram>{PAGE}</diagram></mxfile>', encoding="utf-8")
    logger = ConversionLogger()
    logger.logger.propagate = True
    bad, good = (page.model for page in read_pages(path, logger))
    assert "Page 'Bad' could not be read" in caplog.text
    assert [warning.message for warning in logger.get_warnings()] == ["Page 'Bad' could not be read"]
    assert not bad.findall(".//mxCell") and good.findall(".//mxCell")


# ---- cells wrapped in objects ----
GEOMETRY = '<mxGeometry x="10" y="10" width="80" height="40" as="geometry"/>'


def load_elements(tmp_path, cells: str) -> dict:
    """Load a page with the given cells and return its elements by id."""
    path = tmp_path / "page.drawio"
    path.write_text(
        f'<mxfile><diagram><mxGraphModel><root><mxCell id="0"/><mxCell id="1" parent="0"/>{cells}'
        "</root></mxGraphModel></diagram></mxfile>", encoding="utf-8",
    )
    return {element.id: element for page in DrawIOLoader().load(path) for element in page.elements}


@pytest.mark.parametrize("tag", ["UserObject", "object"])
def test_shape_with_custom_data_keeps_text_and_connector(tmp_path, tag) -> None:
    elements = load_elements(tmp_path, (
        f'<{tag} id="a" label="Hello" owner="me"><mxCell style="" vertex="1" parent="1">{GEOMETRY}</mxCell></{tag}>'
        '<mxCell id="b" vertex="1" parent="1"><mxGeometry x="200" y="10" width="80" height="40" as="geometry"/></mxCell>'
        '<mxCell id="e" edge="1" parent="1" source="a" target="b"><mxGeometry relative="1" as="geometry"/></mxCell>'
    ))
    assert elements["a"].label.paragraphs[0].runs[0].text == "Hello"
    assert elements["e"].points[0] == (90, 30)


@pytest.mark.parametrize("name, color", [("red", "FF0000"), ("LightBlue", "ADD8E6"), ("light-dark(navy, white)", "000080")])
def test_color_names(name, color) -> None:
    assert str(ColorParser.parse(name)) == color


def test_hidden_layers_are_left_out(tmp_path) -> None:
    elements = load_elements(tmp_path, (
        '<mxCell id="layer" parent="0" visible="0"/>'
        f'<mxCell id="group" vertex="1" parent="layer">{GEOMETRY}</mxCell>'
        f'<mxCell id="child" vertex="1" parent="group">{GEOMETRY}</mxCell>'
        f'<mxCell id="shown" vertex="1" parent="1">{GEOMETRY}</mxCell>'
        '<mxCell id="edge" edge="1" parent="1" source="child" target="shown"><mxGeometry relative="1" as="geometry"/></mxCell>'
    ))
    assert set(elements) == {"shown"}
