"""
Adds lines and connectors to slides.
"""
import math
from typing import List, Optional, Sequence, Tuple

from lxml import etree as ET
from pptx.enum.shapes import MSO_CONNECTOR

from ..data.lines import is_native_arrow, map_arrow_type_with_size
from ..geom.polyline import cut_start, distance_to_segment, path_segments
from ..geom.units import px_to_emu
from ..model.intermediate import Arrow, ConnectorElement, Style
from .connector_shape import set_elbow_geometry
from .line_jumps import jump_paths
from .markers import add_marker, find_marker
from .shape_ids import add_freeform
from .sketch import sketch_line
from .xml import a, add_fill, set_line, set_shadow

Point = Tuple[float, float]

# The start of a path, and its lines and curves
Path = Sequence[Tuple[Point, ...]]

# A line, a quadratic and a cubic curve: by the number of their points
_COMMANDS = ("lnTo", "quadBezTo", "cubicBezTo")

# Bends smaller than this (px) are left out
_STRAIGHT_TOLERANCE = 0.5

# Lines at least this thick (px) get large arrowheads if the style has no size
_THICK_LINE = 2.5
_LARGE_ARROW = 12.0


def _to_emu(point: Point) -> Tuple[int, int]:
    return int(px_to_emu(point[0])), int(px_to_emu(point[1]))


def add_line(shapes, start: Point, end: Point, style: Style):
    """Add a straight line without arrowheads."""
    line = shapes.add_connector(MSO_CONNECTOR.STRAIGHT, *map(px_to_emu, (*start, *end)))
    _paint(line, style)
    return line


def add_connector(shapes, connector: ConnectorElement):
    """
    Add a native connector, or a freeform if PowerPoint has none with this path.

    Returns the native connector, or None for a freeform.
    """
    points = connector.points if connector.bezier else _simplify(connector.points)
    style = connector.style
    start, end = connector.start_arrow, connector.end_arrow
    start_marker = None if start is None or is_native_arrow(start) else find_marker(start, style.stroke_width, True)
    end_marker = None if end is None or is_native_arrow(end) else find_marker(end, style.stroke_width, False)
    path = cut_start(points, start_marker.cut if start_marker else 0.0)
    path = cut_start(path[::-1], end_marker.cut if end_marker else 0.0)[::-1]

    native = None
    if connector.jumps:
        _add_jumping_line(shapes, path, connector)
    else:
        line = native = shapes.add_connector(MSO_CONNECTOR.STRAIGHT, *map(px_to_emu, (*path[0], *path[-1])))
        # Elbow connectors have sharp corners, so they are only for lines that can follow a shape
        is_rounded = connector.corner_radius > 0 and not connector.curved
        is_loose = not connector.source_id and not connector.target_id
        needs_freeform = connector.bezier or (is_rounded and is_loose)
        if len(points) > 2 and (needs_freeform or not set_elbow_geometry(line, path, connector.curved)):
            shapes._spTree.remove(line._element)
            line, native = _add_freeform(shapes, path, connector, line.shape_id), None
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
    return native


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
    sketch_line(line, style, is_line=True)
    set_shadow(line, style.shadow)


def _add_paths(shapes, paths: Sequence[Path], shape_id: Optional[int] = None):
    """Add a freeform with open paths. Their positions are in EMU."""
    xs, ys = zip(*(point for path in paths for segment in path for point in segment))
    left, top = min(xs), min(ys)
    line = add_freeform(shapes, left, top, max(xs) - left, max(ys) - top, shape_id)
    add_fill(line._element.spPr, None)
    node = line._element.spPr.find(f".//{a('path')}")
    for start, *segments in paths:
        for name, segment in [("moveTo", start), *((_COMMANDS[len(segment) - 1], segment) for segment in segments)]:
            command = ET.SubElement(node, a(name))
            for x, y in segment:
                ET.SubElement(command, a("pt"), x=str(math.floor(x - left)), y=str(math.floor(y - top)))
    return line


def _add_freeform(shapes, points: List[Point], connector: ConnectorElement, shape_id: int):
    """Add an open path through the points."""
    corners = [_to_emu(point) for point in points]
    radius = px_to_emu(connector.corner_radius)
    path = ((corners[0],), *path_segments(corners, connector.curved, connector.bezier, radius))
    return _add_paths(shapes, [path], shape_id)


def _add_jumping_line(shapes, points: List[Point], connector: ConnectorElement) -> None:
    """Add a path that jumps over others, as up to three freeforms."""
    paths = [
        [tuple(map(_to_emu, segment)) for segment in path]
        for path in jump_paths(points, connector.jumps, connector.corner_radius)
    ]
    start, end = (
        arrow if arrow and is_native_arrow(arrow) else None for arrow in (connector.start_arrow, connector.end_arrow)
    )
    # Every path of a freeform has the arrowheads, so the ends of a line with gaps are shapes of their own
    first, last = (1 if start else 0), len(paths) - (1 if end else 0)
    parts = [(paths, start, end)]
    if len(paths) > 1:
        parts = [(paths[:first], start, None), (paths[first:last], None, None), (paths[last:], None, end)]
    for part, start_arrow, end_arrow in parts:
        if part:
            line = _add_paths(shapes, part)
            if connector.id:
                line.name = f"drawio2pptx:connector:{connector.id}"
            _paint(line, connector.style, start_arrow, end_arrow)


def _simplify(points: List[Point]) -> List[Point]:
    """Leave out points that lie on a straight line. Only the two ends remain if the whole path is straight."""
    result = [points[0]]
    for point, following in zip(points[1:-1], points[2:]):
        if distance_to_segment(point, result[-1], following) > _STRAIGHT_TOLERANCE:
            result.append(point)
    result.append(points[-1])
    bends = (distance_to_segment(point, result[0], result[-1], clamp=False) for point in result[1:-1])
    return result if any(bend > _STRAIGHT_TOLERANCE for bend in bends) else [result[0], result[-1]]
