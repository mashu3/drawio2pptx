"""Checks that draw.io features reach the PowerPoint file (draw.io file in, slide XML out)."""
import base64
import io

import pytest
from lxml import etree as ET
from PIL import Image
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE

from drawio2pptx.loader import DrawIOLoader
from drawio2pptx.writer import PPTXWriter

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
        for page in loader.load(source):
            writer.add_slide(presentation, layout, page.elements)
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


@pytest.mark.parametrize("cells", [
    edge("strokeColor=none;endArrow=classic;"), edge("strokeColor=none;endArrow=oval;endFill=0;"),
    vertex("line;strokeColor=none;"),
])
def test_lines_without_a_color_are_invisible(convert, cells):
    slide = convert(cells)
    lines = find(slide, "//p:cxnSp/p:spPr/a:ln")
    markers = find(slide, "//p:sp[contains(p:nvSpPr/p:cNvPr/@name, 'marker')]/p:spPr/a:ln")
    assert lines and all(line.xpath("a:noFill") and not line.xpath("a:solidFill") for line in lines + markers)


def test_curved_connectors(convert):
    slide = convert(edge("edgeStyle=orthogonalEdgeStyle;curved=1;"))
    assert find(slide, "//p:cxnSp/p:spPr/a:prstGeom/@prst")[0].startswith("curvedConnector")
    points = '<Array as="points"><mxPoint x="250" y="20"/><mxPoint x="200" y="150"/></Array>'
    slide = convert(edge("curved=1;", points))
    assert len(find(slide, "//a:custGeom//a:quadBezTo")) == 2
    assert find(slide, "//a:custGeom//a:lnTo") == []


# ---- line breaks ----
@pytest.mark.parametrize("style, label, wrap", [
    ("whiteSpace=wrap;", "日本語の長い説明文は図形の中で折り返される", "square"),
    ("whiteSpace=wrap;", "中文句子没有空格但是需要换行", "square"),
    ("whiteSpace=wrap;", "two words", "square"),
    ("whiteSpace=wrap;", "Supercalifragilistic", "none"),  # PowerPoint would break within the word
    ("", "日本語の長い説明文は図形の中で折り返される", "none"),
])
def test_line_breaks_need_a_place_to_break(convert, style, label, wrap):
    assert find(convert(vertex(style, label)), "//a:bodyPr/@wrap") == [wrap]


# ---- labels next to a shape ----
def find_label(slide):
    shapes = [part for s in slide.shapes for part in (s.shapes if s.shape_type == MSO_SHAPE_TYPE.GROUP else [s])]
    return next(s for s in shapes if s.has_text_frame and s.text_frame.text == "Text")


def margins(shape) -> tuple:
    frame = shape.text_frame
    return tuple(m / 9525 for m in (frame.margin_left, frame.margin_top, frame.margin_right, frame.margin_bottom))


@pytest.mark.parametrize("position, box, anchor, insets", [
    ("labelPosition=right;verticalLabelPosition=middle;align=left;spacingLeft=20;", (160, 40), "ctr", (22, 2, 0, 2)),
    ("labelPosition=left;align=right;", (-80, 40), "ctr", (0, 2, 2, 2)),
    ("verticalLabelPosition=top;verticalAlign=bottom;", (40, -20), "b", (0, 2, 0, 3)),
    ("verticalLabelPosition=bottom;verticalAlign=top;spacing=5;", (40, 100), "t", (3, 10, 3, 5)),
    ("labelPosition=right;verticalLabelPosition=bottom;verticalAlign=top;", (160, 100), "t", (0, 7, 0, 2)),
])
@pytest.mark.parametrize("shape", ["ellipse;", f"shape=image;image={PIXEL};", "triangle;flipH=1;"])
def test_label_next_to_shape(convert, shape, position, box, anchor, insets):
    """The label gets an area of the size of the shape, on the side that the style names."""
    slide = convert(vertex(shape + position, "Text", x=340, y=340))
    label = find_label(slide)
    assert (label.left / 9525 - 300, label.top / 9525 - 300) == box
    assert (label.width / 9525, label.height / 9525) == (120, 60)
    assert margins(label) == insets
    assert label.text_frame._txBody.bodyPr.get("anchor") == anchor


@pytest.mark.parametrize("position", ["", "labelPosition=center;verticalLabelPosition=middle;verticalAlign=middle;"])
def test_label_of_image_is_below_it_by_default(convert, position):
    label = find_label(convert(vertex(f"shape=image;image={PIXEL};{position}", "Text")))
    assert label.top / 9525 == 100
    assert label.text_frame._txBody.bodyPr.get("anchor") == "t"


@pytest.mark.parametrize("style, larger", [
    ("labelPosition=right;align=left;", True),
    ("labelPosition=right;align=left;whiteSpace=wrap;", False),
    ("", False),
])
def test_slide_has_room_for_labels(style, larger):
    """A label that runs past the edge of the page counts for the size of the slide."""
    page = ET.fromstring(
        '<mxGraphModel pageWidth="300" pageHeight="300"><root><mxCell id="0"/><mxCell id="1" parent="0"/>'
        + vertex(style, "A long label that takes more room than the shape itself") + "</root></mxGraphModel>"
    )
    result = DrawIOLoader().extract_page(page)
    assert (result.width > 300, result.height) == (larger, 300)


# ---- stacking order ----
def test_shapes_with_children_keep_their_place(convert):
    """A card on a panel stays in front of the panel, and its content in front of the card."""
    child = '<mxCell id="icon" vertex="1" parent="card"><mxGeometry x="5" y="5" width="20" height="20" as="geometry"/></mxCell>'
    slide = convert(child + vertex(id="panel") + vertex("container=1;", id="card") + vertex(id="last"))
    assert [shape.name.split(":")[-1] for shape in slide.shapes] == ["panel", "card", "last"]
    assert [shape.name for shape in slide.shapes[1].shapes] == ["drawio2pptx:shape:card", "drawio2pptx:shape:icon"]


# ---- space around labels ----
@pytest.mark.parametrize("style, expected", [
    ("", (0, 2, 0, 2)),
    ("align=left;verticalAlign=top;", (2, 7, 0, 2)),
    ("align=right;verticalAlign=bottom;", (0, 2, 2, 3)),
    ("align=left;verticalAlign=top;spacing=10;spacingLeft=40;spacingTop=-4;", (50, 11, 8, 10)),
    ("spacing=x;", (0, 2, 0, 2)),
    ("overflow=fill;spacing=10;", (0, 0, 0, 0)),
])
def test_space_around_label(convert, style, expected):
    """spacing and spacingTop etc. add up, and draw.io adds 5 px at the top and 1 px at the bottom."""
    assert margins(find_label(convert(vertex(style, "Text")))) == expected


# ---- size of images ----
@pytest.mark.parametrize("size, style, box", [
    ((20, 40), "", (85, 40, 30, 60)),  # tall
    ((40, 10), "", (40, 55, 120, 30)),  # wide
    ((20, 40), "imageAspect=0;", (40, 40, 120, 60)),
])
def test_image_fits_inside_shape(convert, size, style, box):
    """The shape is 120 x 60 px at (40, 40)."""
    stream = io.BytesIO()
    Image.new("RGB", size).save(stream, "PNG")
    data = base64.b64encode(stream.getvalue()).decode()
    picture, = convert(vertex(f"shape=image;{style}image=data:image/png,{data};"))._element.xpath("//p:pic/p:spPr/a:xfrm")
    assert (picture.off.x / 9525, picture.off.y / 9525, picture.ext.cx / 9525, picture.ext.cy / 9525) == box


@pytest.mark.parametrize("style, title", [
    ("swimlane;startSize=20;", (120, 20)),
    ("swimlane;startSize=20;horizontal=0;", (20, 60)),
    ("swimlane;", (120, 23)),
    ("swimlane;startSize=0;", (120, 60)),
    ("shape=table;startSize=30;", (120, 30)),
    ("shape=table;", (120, 40)),
    ("shape=tableRow;horizontal=0;startSize=30;", (30, 60)),
    ("shape=umlLifeline;", (120, 40)),
    ("shape=umlLifeline;size=10;", (120, 10)),
    ("shape=umlLifeline;size=90;", (120, 60)),  # not more than the shape
    ("shape=umlFrame;", (60, 30)),
    ("shape=umlFrame;width=80;height=x;", (80, 30)),
])
def test_title_is_in_the_header(convert, style, title):
    """The margins keep the label out of the rest of the shape."""
    left, top, right, bottom = margins(find_label(convert(vertex(style, "Text"))))
    x, y = (2, 0) if "horizontal=0" in style else (0, 2)  # The space turns with the text
    assert (left, top) == (x, y)
    assert (120 - (right - x), 60 - (bottom - y)) == title


def test_swimlane_without_start_size_has_a_header_line(convert):
    line, = convert(vertex("swimlane;"))._element.xpath("//p:cxnSp/p:spPr/a:xfrm")
    assert line.off.y / 9525 == 40 + 23


@pytest.mark.parametrize("style, anchor, align", [
    ("text;", "t", "l"),
    ("text;html=1;align=center;verticalAlign=middle;", "ctr", "ctr"),
    ("text;align=right;", "t", "r"),
    ("rounded=0;", "ctr", "ctr"),
])
@pytest.mark.parametrize("html", ["", "html=1;"])
def test_text_style_starts_at_the_top_left(convert, style, anchor, align, html):
    label = find_label(convert(vertex(style + html, "Text")))
    assert label.text_frame._txBody.bodyPr.get("anchor") == anchor
    assert label._element.xpath(".//a:p/a:pPr/@algn") == [align]


# ---- icons, cylinders and documents ----
@pytest.mark.parametrize("style, icon", [
    ("", (7, 18, 24, 24)),
    ("label;", (7, 9, 42, 42)),
    ("imageWidth=20;imageHeight=10;imageAlign=center;imageVerticalAlign=top;", (50, 7, 20, 10)),
    ("imageAlign=right;imageVerticalAlign=bottom;spacing=10;", (81, 21, 24, 24)),
])
def test_image_of_a_box_is_an_icon(convert, style, icon):
    """Only shape=image is an image; any other box keeps its look and shows a small icon."""
    slide = convert(vertex(f"{style}fillColor=#FF0000;image={PIXEL};", "Text"))
    picture, = find(slide, "//p:pic/p:spPr/a:xfrm")
    assert (picture.off.x / 9525 - 40, picture.off.y / 9525 - 40, picture.ext.cx / 9525, picture.ext.cy / 9525) == icon
    assert find(slide, "//p:sp/p:spPr/a:solidFill/a:srgbClr/@val") == ["FF0000"]
    assert find_label(slide).top / 9525 == 40


def test_label_style_puts_the_text_beside_the_icon(convert):
    label = find_label(convert(vertex(f"label;image={PIXEL};", "Text")))
    assert margins(label)[0] == pytest.approx(54 - 9 * 0.29289, abs=0.01)  # less what the round corner keeps free
    assert label.text_frame.paragraphs[0].runs[0].font.bold


def test_image_style_may_be_named_anywhere(convert):
    slide = convert(vertex(f"html=1;image;image={PIXEL};", "Text"))
    assert find(slide, "//p:pic/p:spPr/a:xfrm/a:ext/@cy") == [str(60 * 9525)]
    assert find_label(slide).top / 9525 == 100


@pytest.mark.parametrize("style, top, bottom", [
    ("shape=cylinder3;size=10;", 2 - 20, 2 - 10),  # PowerPoint itself leaves 20 and 10 px free
    ("shape=cylinder3;size=10;boundedLbl=1;", 2, 2 + 3 - 10),
    ("shape=cylinder3;size=10;boundedLbl=1;lid=0;", 2 + 10, 2 + 1.5),
    ("shape=document;", 2, 2 - 60 * 0.198056),
    ("shape=document;boundedLbl=1;", 2, 2 + 18 - 60 * 0.198056),
])
def test_label_of_cylinders_and_documents(convert, style, top, bottom):
    label = find_label(convert(vertex(style, "Text")))
    assert (margins(label)[1], margins(label)[3]) == pytest.approx((top, bottom), abs=0.01)


@pytest.mark.parametrize("style, insets", [
    ("", (0, 2, 0, 2)),
    ("boundedLbl=1;", (0, 17, 0, 2)),
    ("boundedLbl=1;labelInHeader=1;tabWidth=50;tabHeight=30;", (70, 2, 0, 32)),
    ("boundedLbl=1;labelInHeader=1;tabWidth=50;tabHeight=30;tabPosition=left;", (0, 2, 70, 32)),
])
def test_label_of_a_folder(convert, style, insets):
    assert margins(find_label(convert(vertex(f"shape=folder;{style}", "Text")))) == insets


def test_lid_of_a_cylinder_has_its_size(convert):
    slide = convert(vertex("shape=cylinder3;size=10;"))
    assert find(slide, "//a:prstGeom[@prst='can']/a:avLst/a:gd/@fmla") == ["val 33333"]


# ---- hidden parts ----
@pytest.mark.parametrize("style, texts", [("", ["T"]), ("noLabel=0;", ["T"]), ("noLabel=1;", [])])
def test_hidden_labels(convert, style, texts):
    assert find(convert(vertex(style, "T")), "//a:t/text()") == texts


def test_contents_of_collapsed_containers(convert):
    """They are hidden, and their connectors end at the outermost collapsed container."""
    def cell(id, parent, attributes="", geometry='width="80" height="40"'):
        return f'<mxCell id="{id}" parent="{parent}" {attributes}><mxGeometry {geometry} as="geometry"/></mxCell>'

    slide = convert(
        cell("outer", "1", 'vertex="1" collapsed="1"') + cell("inner", "outer", 'vertex="1" collapsed="1"')
        + cell("a", "inner", 'vertex="1"') + cell("b", "1", 'vertex="1"', 'x="200" width="80" height="40"')
        + cell("inside", "outer", 'edge="1" source="inner" target="b"') + cell("e", "1", 'edge="1" source="a" target="b"')
    )
    names = [name.split(":")[-1] for name in find(slide, "//p:cNvPr/@name")[1:]]
    assert names == ["outer", "b", "e"]
    assert find(slide, "//a:stCxn/@id") == find(slide, "//p:cNvPr[contains(@name, 'outer')]/@id")


def test_connectors_are_attached_to_tables(convert):
    """In PowerPoint, a connector follows a table, but not one of its rows."""
    row = "shape=tableRow;horizontal=0;startSize=0;top=0;left=0;bottom=0;right=0;fillColor=none;"
    cells = (
        '<mxCell id="t" style="shape=table;startSize=0;childLayout=tableLayout;" vertex="1" parent="1">'
        '<mxGeometry x="40" y="40" width="100" height="60" as="geometry"/></mxCell>'
        f'<mxCell id="r" style="{row}" vertex="1" parent="t"><mxGeometry width="100" height="60" as="geometry"/></mxCell>'
        '<mxCell id="c" value="Cell" style="shape=partialRectangle;fillColor=none;" vertex="1" parent="r">'
        '<mxGeometry width="100" height="60" as="geometry"/></mxCell>'
        '<mxCell id="e" edge="1" parent="1" source="{}"><mxGeometry relative="1" as="geometry">'
        '<mxPoint x="300" y="70" as="targetPoint"/></mxGeometry></mxCell>'
    )
    slide = convert(cells.format("t"))
    frame, = slide._element.xpath("//p:graphicFrame/p:nvGraphicFramePr/p:cNvPr")
    assert find(slide, "//a:stCxn/@id") == [frame.get("id")]
    assert find(slide, "//a:stCxn/@idx") == ["3"]
    assert not convert(cells.format("r"))._element.xpath("//p:graphicFrame")
