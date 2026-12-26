"""
Finds where connectors jump over the ones that were drawn before them.
"""
import math
from typing import Dict, List, Mapping, NamedTuple, Optional, Sequence, Tuple

from lxml import etree as ET

from ..data.shapes import style_number
from ..geom.polyline import distance_to_segment
from ..model.intermediate import ConnectorElement, Element, LineJumps

Point = Tuple[float, float]

# Points nearer to each other or to a line than this (px) are the same or on it
_TOLERANCE = 0.5

_DEFAULT_JUMP_SIZE = 6.0


class _Segment(NamedTuple):
    start: Point
    end: Point
    before: Optional[Point]  # Where the segment before it starts
    after: Optional[Point]  # Where the segment after it ends


def _get_segments(points: Sequence[Point]) -> List[_Segment]:
    """The straight lines of a path. Bends smaller than 1 px are left out."""
    result: List[_Segment] = []
    index, before = 0, None
    while index < len(points) - 1:
        start = points[index]
        while index < len(points) - 2 and distance_to_segment(points[index + 1], start, points[index + 2]) < 1:
            index += 1
        after = points[index + 2] if index < len(points) - 2 else None
        result.append(_Segment(start, points[index + 1], before, after))
        before = start
        index += 1
    return result


def _is_same(first: Point, second: Point) -> bool:
    return abs(first[0] - second[0]) <= _TOLERANCE and abs(first[1] - second[1]) <= _TOLERANCE


def _intersect(line: _Segment, other: _Segment) -> Optional[Point]:
    """Where a line jumps over another one. It does not where they only touch, or run on top of each other."""
    (x1, y1), (x2, y2), (x3, y3), (x4, y4) = line.start, line.end, other.start, other.end
    divisor = (y4 - y3) * (x2 - x1) - (x4 - x3) * (y2 - y1)
    if not divisor:
        return None
    part = ((x4 - x3) * (y1 - y3) - (y4 - y3) * (x1 - x3)) / divisor
    other_part = ((x2 - x1) * (y1 - y3) - (y2 - y1) * (x1 - x3)) / divisor
    if not (-1e-6 <= part <= 1 + 1e-6 and -1e-6 <= other_part <= 1 + 1e-6):
        return None
    point = (x1 + part * (x2 - x1), y1 + part * (y2 - y1))
    if _is_same(point, line.start) or _is_same(point, line.end):
        return None
    for ends in ((other.before, other.start), (other.end, other.after)):
        if None not in ends and all(
            distance_to_segment(end, line.start, line.end, clamp=False) <= _TOLERANCE for end in ends
        ):
            return None
    return point


def _find_jumps(points: Sequence[Point], others: Sequence[Sequence[_Segment]]) -> List[Point]:
    """The points where a path crosses others, in the order of the path."""
    result: List[Point] = []
    for line in _get_segments(points):
        found: List[Point] = []
        for other in (segment for segments in others for segment in segments):
            point = _intersect(line, other)
            if point and not any(_is_same(point, known) for known in found):
                found.append(point)
        result += sorted(found, key=lambda point: math.dist(line.start, point))
    return result


def _get_layer(cell: ET.Element, by_id: Dict[Optional[str], ET.Element]) -> ET.Element:
    """The layer that a cell is on: its ancestor below the root of the page."""
    seen = {cell}
    while True:
        parent = by_id.get(cell.get("parent"))
        if parent is None or parent in seen or parent.get("parent") is None:
            return cell
        seen.add(parent)
        cell = parent


def add_line_jumps(
    items: List[Tuple[ET.Element, List[Element]]], lines: Dict[ET.Element, Tuple[Mapping[str, str], List[Point]]],
    cells: List[ET.Element],
) -> None:
    """Set the jumps of connectors. The items are in the order they are drawn, and the lines are styles and paths."""
    if all(values.get("jumpStyle", "none") == "none" for values, _ in lines.values()):
        return
    by_id = {cell.get("id"): cell for cell in cells}
    drawn: List[Tuple[ET.Element, List[_Segment]]] = []
    for cell, elements in items:
        values, path = lines.get(cell, ({}, []))
        # Curves neither jump nor are jumped over
        if not path or values.get("curved") == "1":
            continue
        if values.get("jumpStyle", "none") != "none":
            layer = _get_layer(cell, by_id) if values.get("jumpLayers") == "0" else None
            points = _find_jumps(
                path,
                [segments for other, segments in drawn if layer is None or _get_layer(other, by_id) is layer],
            )
            size = (int(style_number(values, "jumpSize", _DEFAULT_JUMP_SIZE)) - 2) / 2
            size += style_number(values, "strokeWidth", 1.0)
            for element in elements:
                if points and size > 0 and isinstance(element, ConnectorElement):
                    element.jumps = LineJumps(values["jumpStyle"], size, points)
        if values.get("noJump") != "1":
            drawn.append((cell, _get_segments(path)))
