"""
Paths of connectors. The expected paths are the ones that draw.io itself draws
(absolutePoints of its viewer) for the same diagrams.
"""
import pytest
from lxml import etree as ET

from drawio2pptx.geom.perimeter import anchor_point, perimeter_point
from drawio2pptx.geom.routing import tidy
from drawio2pptx.io.drawio_loader import DrawIOLoader
from drawio2pptx.model.intermediate import ShapeElement

ELBOW = "edgeStyle=elbowEdgeStyle;"
VERTICAL = "edgeStyle=elbowEdgeStyle;elbow=vertical;"
ORTHOGONAL = "edgeStyle=orthogonalEdgeStyle;"


def path(style, source=(0, 0, 120, 60), target=(300, 240, 100, 40), waypoints=(), shape_style="", ends=""):
    """The path of one connector between two shapes; a missing shape leaves the end at a point."""
    root = ET.fromstring('<mxGraphModel><root><mxCell id="0"/><mxCell id="1" parent="0"/></root></mxGraphModel>')
    cells = root.find("root")
    cell = ET.Element("mxCell", id="edge", style=style, edge="1", parent="1")
    for name, box in (("source", source), ("target", target)):
        if box is None:
            continue
        shape = ET.SubElement(cells, "mxCell", id=name, style=f"{shape_style}html=1;", vertex="1", parent="1")
        keys = ("x", "y", "width", "height")
        ET.SubElement(shape, "mxGeometry", {**dict(zip(keys, map(str, box))), "as": "geometry"})
        cell.set(name, name)
    cells.append(cell)
    points = "".join(f'<mxPoint x="{x}" y="{y}"/>' for x, y in waypoints)
    cell.append(ET.fromstring(
        f'<mxGeometry relative="1" as="geometry">{ends}<Array as="points">{points}</Array></mxGeometry>'
    ))
    elements = {e.id: e for e in DrawIOLoader().extract_elements(root)}
    # A diagram that leaves the page on the left or at the top is moved, so count from the source
    left, top = elements["source"].x - source[0], elements["source"].y - source[1]
    return [(round(x - left, 1), round(y - top, 1)) for x, y in elements["edge"].points]


@pytest.mark.parametrize("style, waypoints, expected", [
    # Halfway between the shapes, sideways or downwards first
    (ELBOW, [], [(120, 30), (210, 30), (210, 260), (300, 260)]),
    (VERTICAL, [], [(60, 60), (60, 150), (350, 150), (350, 240)]),
    # The waypoint moves the middle segment
    (VERTICAL, [(200, 100)], [(60, 60), (60, 100), (350, 100), (350, 240)]),
    (ELBOW, [(150, 100)], [(120, 30), (150, 30), (150, 260), (300, 260)]),
    # Beside or below both shapes, whatever the style asks for
    (VERTICAL, [(-50, 100)], [(0, 30), (-50, 30), (-50, 260), (300, 260)]),
    (ELBOW, [(200, 400)], [(60, 60), (60, 400), (350, 400), (350, 280)]),
])
def test_elbow_connectors(style, waypoints, expected):
    assert path(style, waypoints=waypoints) == expected


def test_elbow_connector_is_straight_between_shapes_side_by_side():
    assert path(VERTICAL, target=(300, 10, 100, 40)) == [(120, 30), (300, 30)]


@pytest.mark.parametrize("style, target, waypoints, expected", [
    # Leaves sideways and enters from above, or straight on if the shapes are in line
    ("", (300, 240, 100, 40), [], [(120, 30), (350, 30), (350, 240)]),
    ("", (30, 240, 100, 40), [], [(60, 60), (60, 150), (80, 150), (80, 240)]),
    # A waypoint sets the position of a segment, even if it is not on the axis of the shapes
    ("", (300, 240, 100, 40), [(200, 30)], [(120, 30), (200, 30), (200, 260), (300, 260)]),
    ("", (300, 240, 100, 40), [(200, 150)], None),
    # Around the shape, if the sides are given
    ("exitX=0;exitY=0.5;entryX=1;entryY=0.5;", (300, 240, 100, 40), [],
     [(0, 30), (-10, 30), (-10, 150), (410, 150), (410, 260), (400, 260)]),
])
def test_orthogonal_connectors(style, target, waypoints, expected):
    points = path(ORTHOGONAL + style, target=target, waypoints=waypoints)
    if expected is not None:
        assert points == expected
    assert all(a[0] == b[0] or a[1] == b[1] for a, b in zip(points, points[1:]))


def test_port_constraint_sets_the_side():
    assert path(ORTHOGONAL + "targetPortConstraint=eastwest;") == [(60, 60), (60, 260), (300, 260)]


@pytest.mark.parametrize("target, expected", [
    ((300, 240, 100, 40), [(120, 30), (150, 30), (270, 260), (300, 260)]),
    ((0, 240, 120, 60), [(120, 30), (150, 30), (150, 270), (120, 270)]),
])
def test_entity_relation_connectors(target, expected):
    assert path("edgeStyle=entityRelationEdgeStyle;", target=target) == expected


def test_unattached_end_stays_where_it_was_drawn():
    ends = '<mxPoint x="310" y="250" as="targetPoint"/>'
    assert path(ORTHOGONAL, target=None, ends=ends)[-1] == (310, 250)


def test_tidy_drops_points_that_change_nothing():
    assert tidy([(0, 0), (0, 0.4), (5, 0), (9, 0), (9, 7), (9, 7.5)]) == [(0, 0), (9, 0), (9, 7.5)]


@pytest.mark.parametrize("shape_type, style, towards, orthogonal, expected", [
    ("rectangle", {}, (300, 50), False, (100, 50)),
    ("rectangle", {}, (300, 80), True, (100, 80)),
    ("rhombus", {}, (75, 300), True, (75, 75)),
    ("ellipse", {}, (300, 50), False, (100, 50)),
    ("ellipse", {}, (80, 300), True, (80, 90)),
    ("rectangle", {"perimeter": "none"}, (300, 50), False, (50, 50)),
    ("rectangle", {"perimeter": "orthogonalPerimeter"}, (300, 80), False, (100, 80)),
    ("rectangle", {"perimeter": "hexagonPerimeter"}, (300, 25), True, (87.5, 25)),
    ("rectangle", {"perimeterSpacing": "5"}, (300, 50), False, (105, 50)),
    ("triangle", {"flipH": "1"}, (-300, 50), False, (0, 50)),
])
def test_perimeter_point(shape_type, style, towards, orthogonal, expected):
    shape = ShapeElement(x=0, y=0, w=100, h=100, shape_type=shape_type, style_values=style)
    assert perimeter_point(shape, towards, orthogonal) == pytest.approx(expected)


def test_perimeter_point_of_a_rotated_shape():
    shape = ShapeElement(x=0, y=0, w=100, h=40, style_values={"rotation": "90"})
    assert perimeter_point(shape, (50, 300)) == pytest.approx((50, 70))


@pytest.mark.parametrize("direction, rel, expected", [
    ("east", (1, 0.5), (100, 50)), ("east", (0, 0.5), (0, 50)), ("east", (0.5, 0), (50, 25)),
    ("north", (1, 0.5), (50, 0)), ("south", (1, 0.5), (50, 100)), ("west", (1, 0.5), (0, 50)),
])
def test_anchor_points_turn_with_a_triangle(direction, rel, expected):
    triangle = ShapeElement(x=0, y=0, w=100, h=100, shape_type="triangle", style_values={"direction": direction})
    assert anchor_point(triangle, *rel) == pytest.approx(expected)


def test_anchor_point_offset_and_off_the_outline():
    shape = ShapeElement(x=10, y=20, w=100, h=50)
    assert anchor_point(shape, 0.25, 0.4, on_outline=False) == pytest.approx((35, 40))
    assert anchor_point(shape, 0.5, 1, dx=2, dy=3, on_outline=False) == pytest.approx((62, 73))
    assert anchor_point(shape, 0, 0.5) == pytest.approx((10, 45))
