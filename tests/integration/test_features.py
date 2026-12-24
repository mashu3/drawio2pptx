"""Checks that draw.io features reach the PowerPoint file (draw.io file in, slide XML out)."""
import pytest
from lxml import etree as ET
from pptx import Presentation

from drawio2pptx.io.drawio_loader import DrawIOLoader
from drawio2pptx.io.pptx_writer import PPTXWriter
from drawio2pptx.model.intermediate import ShapeElement

NS = {
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
}
PIXEL = "data:image/png,iVBORw0KGgoAAAANSUhEUgAAAAIAAAACCAIAAAD91JpzAAAAEElEQVR4nGP8zwACTGCSAQANHQEDgslx/wAAAABJRU5ErkJggg=="


def vertex(style: str = "", label: str = "", id: str = "a", x: int = 40, y: int = 40) -> str:
    value = ET.Element("x", value=label).attrib["value"].replace("&", "&amp;").replace("<", "&lt;").replace('"', "&quot;")
    return (
        f'<mxCell id="{id}" value="{value}" style="{style}" vertex="1" parent="1">'
        f'<mxGeometry x="{x}" y="{y}" width="120" height="60" as="geometry"/></mxCell>'
    )


def edge(style: str = "", points: str = "") -> str:
    """A connector between two shapes, "a" and "b"."""
    return vertex() + vertex(id="b", x=300, y=200) + (
        f'<mxCell id="e" style="{style}" edge="1" parent="1" source="a" target="b">'
        f'<mxGeometry relative="1" as="geometry">{points}</mxGeometry></mxCell>'
    )


@pytest.fixture
def convert(tmp_path):
    """Convert cells to a slide that was saved and opened again."""
    def run(cells: str):
        source, target = tmp_path / "in.drawio", tmp_path / "out.pptx"
        source.write_text(
            f'<mxfile><diagram><mxGraphModel><root><mxCell id="0"/><mxCell id="1" parent="0"/>{cells}'
            "</root></mxGraphModel></diagram></mxfile>", encoding="utf-8",
        )
        loader, writer = DrawIOLoader(), PPTXWriter()
        presentation, layout = writer.create_presentation((800, 600))
        for page in loader.load_file(source):
            writer.add_slide(presentation, layout, loader.extract_elements(page))
        presentation.save(target)
        return Presentation(target).slides[0]
    return run


def find(slide, path: str) -> list:
    return slide._element.xpath(path)


# ---- opacity ----
@pytest.mark.parametrize("style, fill, line", [
    ("opacity=50;", ["50000"], ["50000"]),
    ("fillOpacity=20;", ["20000"], []),
    ("strokeOpacity=30;opacity=50;", ["50000"], ["15000"]),
    ("", [], []),
])
def test_opacity_of_shapes(convert, style, fill, line):
    slide = convert(vertex("fillColor=#FF0000;" + style))
    assert find(slide, "//p:sp/p:spPr/a:solidFill/a:srgbClr/a:alpha/@val") == fill
    assert find(slide, "//p:sp/p:spPr/a:ln/a:solidFill/a:srgbClr/a:alpha/@val") == line


def test_opacity_of_gradients_connectors_and_images(convert):
    slide = convert(vertex("fillColor=#FF0000;gradientColor=#0000FF;opacity=40;"))
    assert set(find(slide, "//p:spPr//a:srgbClr/a:alpha/@val")) == {"40000"}
    slide = convert(edge("opacity=40;"))
    assert set(find(slide, "//p:cxnSp//a:ln//a:alpha/@val")) == {"40000"}
    slide = convert(vertex(f"shape=image;image={PIXEL};opacity=40;"))
    assert find(slide, "//a:blip/a:alphaModFix/@amt") == ["40000"]


# ---- text ----
def test_vertical_text(convert):
    assert find(convert(vertex("horizontal=0;", "x")), "//a:bodyPr/@vert") == ["vert270"]
    assert find(convert(vertex("horizontal=1;", "x")), "//a:bodyPr/@vert") == []


@pytest.mark.parametrize("label, attribute, value", [
    ("<s>x</s>", "strike", "sngStrike"),
    ('<span style="text-decoration: line-through">x</span>', "strike", "sngStrike"),
    ("<sup><b>x</b></sup>", "baseline", "30000"),
    ("<sub>x</sub>", "baseline", "-25000"),
])
def test_text_decoration(convert, label, attribute, value):
    slide = convert(vertex("html=1;", f"a {label}"))
    assert [run.get(attribute) for run in find(slide, "//a:rPr")] == [None, value]


def test_strikethrough_of_the_whole_label(convert):
    assert find(convert(vertex("fontStyle=8;", "x")), "//a:rPr/@strike") == ["sngStrike"]
    assert find(convert(vertex("html=1;fontStyle=8;", "<b>x</b>")), "//a:rPr/@strike") == ["sngStrike"]


def test_lists(convert):
    slide = convert(vertex("html=1;", (
        "Title<ul><li>one</li><li>two<ol><li>first</li><li>second</li></ol></li></ul>"
        "<ol><li>a<br>more</li><li>b</li></ol>"
    )))
    lines = []
    for paragraph in find(slide, "//a:p"):
        properties = paragraph.pPr
        bullet = properties.xpath("a:buChar/@char") or properties.xpath("a:buAutoNum/@startAt") or (
            ["1"] if properties.xpath("a:buAutoNum") else [""]
        )
        lines.append(("".join(paragraph.xpath("a:r/a:t/text()")), bullet[0], int(properties.get("marL", 0)) // 342900))
    assert lines == [
        ("Title", "", 0), ("one", "•", 1), ("two", "•", 1), ("first", "1", 2), ("second", "1", 2),
        ("a", "1", 1), ("more", "", 1), ("b", "2", 1),
    ]


# ---- links ----
def with_link(cell: str, link: str) -> str:
    return f'<UserObject id="u" label="x" link="{link}">{cell}</UserObject>'


def test_links_of_shapes_and_labels(convert):
    slide = convert(with_link(vertex(), "https://example.com/?a=1&amp;b=2"))
    (shape,) = slide.shapes
    assert shape.click_action.hyperlink.address == "https://example.com/?a=1&b=2"
    slide = convert(vertex("html=1;", 'see <a href="https://example.com"><b>this</b></a>'))
    runs = slide.shapes[0].text_frame.paragraphs[0].runs
    assert [run.hyperlink.address for run in runs] == [None, "https://example.com"]


@pytest.mark.parametrize("link", ["data:page/id,abc", "javascript:alert(1)"])
def test_links_that_powerpoint_cannot_open_are_left_out(convert, link):
    slide = convert(with_link(vertex(), link))
    assert find(slide, "//a:hlinkClick") == []


# ---- connectors ----
def test_connector_is_attached_to_its_shapes(convert):
    slide = convert(edge("edgeStyle=orthogonalEdgeStyle;"))
    (line,) = find(slide, "//p:cxnSp")
    assert line.xpath("p:spPr/a:prstGeom/@prst")[0].startswith("bentConnector")
    names = {shape.shape_id: shape.name for shape in slide.shapes}
    ends = line.xpath("p:nvCxnSpPr/p:cNvCxnSpPr/*")
    assert [end.tag.split("}")[1] for end in ends] == ["stCxn", "endCxn"]
    assert [names[int(end.get("id"))] for end in ends] == ["drawio2pptx:shape:a", "drawio2pptx:shape:b"]


def test_curved_connectors(convert):
    slide = convert(edge("edgeStyle=orthogonalEdgeStyle;curved=1;"))
    assert find(slide, "//p:cxnSp/p:spPr/a:prstGeom/@prst")[0].startswith("curvedConnector")
    points = '<Array as="points"><mxPoint x="250" y="20"/><mxPoint x="200" y="150"/></Array>'
    slide = convert(edge("curved=1;", points))
    assert len(find(slide, "//a:custGeom//a:quadBezTo")) == 2
    assert find(slide, "//a:custGeom//a:lnTo") == []


@pytest.mark.parametrize("direction, rel, expected", [
    ("east", (1, 0.5), (100, 50)), ("east", (0, 0.5), (0, 50)), ("east", (0.5, 0), (50, 25)),
    ("north", (0.5, 0), (50, 0)), ("north", (0, 0.5), (25, 50)), ("south", (0.5, 1), (50, 100)),
    ("west", (0, 0.5), (0, 50)),
])
def test_connectors_end_on_the_sides_of_a_triangle(direction, rel, expected):
    triangle = ShapeElement(x=0, y=0, w=100, h=100, shape_type="triangle", style_values={"direction": direction})
    assert DrawIOLoader()._calculate_boundary_point(triangle, *rel, 0, 0) == pytest.approx(expected)


@pytest.mark.parametrize("waypoint, vertical, expected", [
    ((-50, 90), False, [(0, 20), (-50, 20), (-50, 220), (0, 220)]),  # beside both shapes
    ((50, 120), True, [(0, 20), (0, 120), (0, 120), (0, 220)]),  # between them
    ((50, 300), False, [(0, 20), (0, 300), (0, 300), (0, 220)]),  # below both
])
def test_waypoint_places_the_middle_of_an_elbow_connector(waypoint, vertical, expected):
    source, target = ShapeElement(x=0, y=0, w=100, h=40), ShapeElement(x=0, y=200, w=100, h=40)
    assert DrawIOLoader._build_elbow_points(source, target, (0, 20), (0, 220), waypoint, vertical) == expected
