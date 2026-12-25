"""
Adds lines and connectors to slides.
"""
import math
from typing import List, Optional, Tuple

from lxml import etree as ET
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE

from ..data.lines import map_arrow_type_with_size, map_dash_pattern
from ..geom.units import px_to_emu
from ..model.intermediate import Arrow, ConnectorElement, Style
from .connector_shape import set_elbow_geometry
from .xml import a, add_fill, set_line

Point = Tuple[float, float]

# Bends smaller than this (px) are left out
_STRAIGHT_TOLERANCE = 0.5

# Lines at least this thick (px) get large arrowheads if the style has no size
_THICK_LINE = 2.5
_LARGE_ARROW = 12.0

# Size (px) of arrowheads in draw.io if the style has none
_DEFAULT_ARROW_SIZE = 6.0


def add_line(shapes, start: Point, end: Point, style: Style):
    """Add a straight line without arrowheads."""
    line = shapes.add_connector(MSO_CONNECTOR.STRAIGHT, *map(px_to_emu, (*start, *end)))
    _paint(line, style)
    return line


def add_connector(shapes, connector: ConnectorElement):
    """Add a native connector, or a freeform if PowerPoint has none with this path."""
    points = _simplify(connector.points)
    ends = []
    for arrow, name in ((connector.start_arrow, "start"), (connector.end_arrow, "end")):
        ends.append(name if arrow and arrow.type.lower() == "oval" and not arrow.filled else None)
    trims = [
        _oval_diameter(arrow, connector.style) / 2 - connector.style.stroke_width / 2 if hollow else 0.0
        for arrow, hollow in zip((connector.start_arrow, connector.end_arrow), ends)
    ]
    path = _trim(_trim(points, trims[0])[::-1], trims[1])[::-1]

    line = shapes.add_connector(MSO_CONNECTOR.STRAIGHT, *map(px_to_emu, (*path[0], *path[-1])))
    if len(points) > 2 and not set_elbow_geometry(line, path, connector.curved):
        shapes._spTree.remove(line._element)
        line = _add_freeform(shapes, path, connector.curved)
    if connector.id:
        line.name = f"drawio2pptx:connector:{connector.id}"
    _paint(
        line, connector.style,
        None if ends[0] else connector.start_arrow, None if ends[1] else connector.end_arrow,
    )

    # PowerPoint has no hollow ovals at the end of lines, so draw them as shapes
    for hollow, arrow, center in zip(ends, (connector.start_arrow, connector.end_arrow), (points[0], points[-1])):
        if hollow:
            marker = _add_oval(shapes, center, _oval_diameter(arrow, connector.style), connector.style)
            marker.name = f"drawio2pptx:marker:open-oval:{connector.id}:{hollow}"
    return line


def _paint(line, style: Style, start: Optional[Arrow] = None, end: Optional[Arrow] = None) -> None:
    element = set_line(line, style.stroke, style.stroke_width, style.stroke_opacity, map_dash_pattern(style.dash))
    # The names are those of OOXML: the head is where the line starts
    for tag, arrow in (("headEnd", start), ("tailEnd", end)):
        if arrow is None:
            continue
        size = arrow.size
        if size is None and style.stroke_width >= _THICK_LINE:
            size = _LARGE_ARROW
        look = map_arrow_type_with_size(arrow.type, size)
        if look:
            ET.SubElement(element, a(tag), type=look[0], w=look[1], len=look[2])
    line.shadow.inherit = style.has_shadow


def _oval_diameter(arrow: Arrow, style: Style) -> float:
    size = _DEFAULT_ARROW_SIZE if arrow.size is None else arrow.size
    return max(size, 1.0, 6.0 + style.stroke_width * 1.25)


def _add_oval(shapes, center: Point, diameter: float, style: Style):
    x, y = center[0] - diameter / 2, center[1] - diameter / 2
    oval = shapes.add_shape(MSO_SHAPE.OVAL, *map(px_to_emu, (x, y, diameter, diameter)))
    add_fill(oval._element.spPr, None)
    set_line(oval, style.stroke, style.stroke_width, style.stroke_opacity)
    oval.shadow.inherit = False
    return oval


def _add_freeform(shapes, points: List[Point], curved: bool):
    """Add an open path through the points. A curve passes the middle of each segment, as in draw.io."""
    corners = [(int(px_to_emu(x)), int(px_to_emu(y))) for x, y in points]
    builder = shapes.build_freeform(*corners[0])
    builder.add_line_segments(corners[1:], close=False)
    line = builder.convert_to_shape()
    add_fill(line._element.spPr, None)
    if not curved or len(points) < 3:
        return line

    path = line._element.spPr.find(f".//{a('path')}")
    corners = [(int(point.get("x")), int(point.get("y"))) for point in path.iter(a("pt"))]
    for line_to in path.findall(a("lnTo")):
        path.remove(line_to)
    for index in range(1, len(corners) - 1):
        control, end = corners[index], corners[index + 1]
        if index < len(corners) - 2:
            end = ((control[0] + end[0]) // 2, (control[1] + end[1]) // 2)
        curve = ET.SubElement(path, a("quadBezTo"))
        for x, y in (control, end):
            ET.SubElement(curve, a("pt"), x=str(x), y=str(y))
    return line


def _distance_to_segment(point: Point, start: Point, end: Point, clamp: bool = True) -> float:
    dx, dy = end[0] - start[0], end[1] - start[1]
    length_squared = dx * dx + dy * dy
    if length_squared <= 1e-9:
        return math.dist(point, start) if clamp else 0.0
    t = ((point[0] - start[0]) * dx + (point[1] - start[1]) * dy) / length_squared
    if clamp:
        t = min(max(t, 0.0), 1.0)
    return math.dist(point, (start[0] + t * dx, start[1] + t * dy))


def _simplify(points: List[Point]) -> List[Point]:
    """Leave out points that lie on a straight line. Only the two ends remain if the whole path is straight."""
    result = [points[0]]
    for point, following in zip(points[1:-1], points[2:]):
        if _distance_to_segment(point, result[-1], following) > _STRAIGHT_TOLERANCE:
            result.append(point)
    result.append(points[-1])
    bends = (_distance_to_segment(point, result[0], result[-1], clamp=False) for point in result[1:-1])
    return result if any(bend > _STRAIGHT_TOLERANCE for bend in bends) else [result[0], result[-1]]


def _trim(points: List[Point], distance: float) -> List[Point]:
    """Shorten a path at its start."""
    points = list(points)
    while distance > 1e-6:
        length = math.dist(points[0], points[1])
        if len(points) > 2 and length <= distance:
            distance -= length
            points.pop(0)
            continue
        if length > 1e-6:
            t = min(distance / length, 0.9)
            (x1, y1), (x2, y2) = points[:2]
            points[0] = (x1 + (x2 - x1) * t, y1 + (y2 - y1) * t)
        break
    return points
