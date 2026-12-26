"""
Adds lines and connectors to slides.
"""
import math
from typing import List, Optional, Tuple

from lxml import etree as ET
from pptx.enum.shapes import MSO_CONNECTOR

from ..data.lines import is_native_arrow, map_arrow_type_with_size
from ..geom.polyline import cut_start, path_segments
from ..geom.units import px_to_emu
from ..model.intermediate import Arrow, ConnectorElement, Style
from .connector_shape import set_elbow_geometry
from .markers import add_marker, find_marker
from .xml import a, add_fill, set_line, set_shadow

Point = Tuple[float, float]

# Bends smaller than this (px) are left out
_STRAIGHT_TOLERANCE = 0.5

# Lines at least this thick (px) get large arrowheads if the style has no size
_THICK_LINE = 2.5
_LARGE_ARROW = 12.0


def add_line(shapes, start: Point, end: Point, style: Style):
    """Add a straight line without arrowheads."""
    line = shapes.add_connector(MSO_CONNECTOR.STRAIGHT, *map(px_to_emu, (*start, *end)))
    _paint(line, style)
    return line


def add_connector(shapes, connector: ConnectorElement):
    """Add a native connector, or a freeform if PowerPoint has none with this path."""
    points = connector.points if connector.bezier else _simplify(connector.points)
    style = connector.style
    start, end = connector.start_arrow, connector.end_arrow
    start_marker = None if start is None or is_native_arrow(start) else find_marker(start, style.stroke_width, True)
    end_marker = None if end is None or is_native_arrow(end) else find_marker(end, style.stroke_width, False)
    path = cut_start(points, start_marker.cut if start_marker else 0.0)
    path = cut_start(path[::-1], end_marker.cut if end_marker else 0.0)[::-1]

    line = shapes.add_connector(MSO_CONNECTOR.STRAIGHT, *map(px_to_emu, (*path[0], *path[-1])))
    if len(points) > 2 and (connector.bezier or not set_elbow_geometry(line, path, connector.curved)):
        shapes._spTree.remove(line._element)
        line = _add_freeform(shapes, path, connector)
    if connector.id:
        line.name = f"drawio2pptx:connector:{connector.id}"
    _paint(line, style, start, end)

    for side, arrow, marker, tip, before in (
        ("start", start, start_marker, points[0], points[1]), ("end", end, end_marker, points[-1], points[-2]),
    ):
        length = math.dist(tip, before)
        if marker and length > 0:
            direction = ((tip[0] - before[0]) / length, (tip[1] - before[1]) / length)
            add_marker(shapes, f"drawio2pptx:marker:{connector.id}:{side}", arrow, marker, tip, direction, style)
    return line


def _paint(line, style: Style, start: Optional[Arrow] = None, end: Optional[Arrow] = None) -> None:
    element = set_line(line, style)
    # The names are those of OOXML: the head is where the line starts
    for tag, arrow in (("headEnd", start), ("tailEnd", end)):
        if arrow is None or not is_native_arrow(arrow):
            continue
        size = arrow.size
        if size is None and style.stroke_width >= _THICK_LINE:
            size = _LARGE_ARROW
        look = map_arrow_type_with_size(arrow.type, size)
        ET.SubElement(element, a(tag), type=look[0], w=look[1], len=look[2])
    set_shadow(line, style.shadow)


def _add_freeform(shapes, points: List[Point], connector: ConnectorElement):
    """Add an open path through the points."""
    corners = [(int(px_to_emu(x)), int(px_to_emu(y))) for x, y in points]
    builder = shapes.build_freeform(*corners[0])
    builder.add_line_segments(corners[1:], close=False)
    line = builder.convert_to_shape()
    add_fill(line._element.spPr, None)
    path = line._element.spPr.find(f".//{a('path')}")
    first = path.find(f".//{a('pt')}")
    left, top = corners[0][0] - int(first.get("x")), corners[0][1] - int(first.get("y"))
    for line_to in path.findall(a("lnTo")):
        path.remove(line_to)
    for segment in path_segments(corners, connector.curved, connector.bezier, px_to_emu(connector.corner_radius)):
        command = ET.SubElement(path, a(("lnTo", "quadBezTo", "cubicBezTo")[len(segment) - 1]))
        for x, y in segment:
            ET.SubElement(command, a("pt"), x=str(math.floor(x - left)), y=str(math.floor(y - top)))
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
