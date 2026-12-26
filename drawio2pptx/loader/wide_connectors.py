"""
Connectors that draw.io draws wider than a line: links, block arrows, tapered lines, pipes and wires.
"""
import math
from dataclasses import replace
from typing import Callable, List, Mapping, NamedTuple, Optional, Tuple

from ..data.shapes import style_number
from ..geom.polyline import cut_start, flatten_path
from ..model.intermediate import SHAPE_FILL, SHAPE_STROKE, ConnectorElement, Element, ShapeElement, VectorPart

Point = Tuple[float, float]

# Of the plain arrow: width of the line, and width and length of the head
_ARROW_WIDTH = 10.0
_ARROW_HEAD = 30.0


class Head(NamedTuple):
    """An arrowhead of a band."""

    length: float
    half_width: float
    notch: float = 0.0  # How deep its back is cut in


def _towards(start: Point, end: Point, distance: float) -> Point:
    part = distance / (math.dist(start, end) or 1.0)
    return (start[0] + (end[0] - start[0]) * part, start[1] + (end[1] - start[1]) * part)


def _normal(start: Point, end: Point) -> Point:
    length = math.dist(start, end) or 1.0
    return ((start[1] - end[1]) / length, (end[0] - start[0]) / length)


def _offset(points: List[Point], half_width: Callable[[float], float]) -> Tuple[List[Point], List[Point]]:
    """
    The two sides of a band along a path. The width depends on the part of the length that is behind (0 to 1).
    """
    points = [point for index, point in enumerate(points) if index == 0 or math.dist(point, points[index - 1]) > 1e-6]
    normals = [_normal(*pair) for pair in zip(points, points[1:])] or [(0.0, 1.0)]
    lengths = [0.0]
    for start, end in zip(points, points[1:]):
        lengths.append(lengths[-1] + math.dist(start, end))
    left, right = [], []
    for index, (x, y) in enumerate(points):
        before, after = normals[max(index - 1, 0)], normals[min(index, len(normals) - 1)]
        dx, dy = before[0] + after[0], before[1] + after[1]
        size = math.hypot(dx, dy)
        if size < 1e-6:  # the path turns back
            dx, dy, size = after[0], after[1], 1.0
        # Longer at corners, but not without limit
        reach = half_width(lengths[index] / (lengths[-1] or 1.0)) / max(0.5, size / 2) / size
        left.append((x + dx * reach, y + dy * reach))
        right.append((x - dx * reach, y - dy * reach))
    return left, right


def _draw_head(tip: Point, base: Point, half_width: float) -> List[Point]:
    nx, ny = _normal(base, tip)
    return [
        (base[0] + nx * half_width, base[1] + ny * half_width), tip,
        (base[0] - nx * half_width, base[1] - ny * half_width),
    ]


def _path(points: List[Point], close: bool) -> List[tuple]:
    return [("L" if index else "M", *point) for index, point in enumerate(points)] + [("Z",)] * close


def _draw_band(
    points: List[Point], half_width: Callable[[float], float], heads: Tuple[Optional[Head], Optional[Head]]
) -> List[tuple]:
    """A band with arrowheads at its start and end."""
    tips = points[0], points[-1]
    if heads[0]:
        points = cut_start(points, heads[0].length)
    if heads[1]:
        points = cut_start(points[::-1], heads[1].length)[::-1]
    bases = points[0], points[-1]
    if heads[0]:
        points = [_towards(points[0], tips[0], heads[0].notch), *points]
    if heads[1]:
        points = [*points, _towards(points[-1], tips[1], heads[1].notch)]
    left, right = _offset(points, half_width)
    outline = left
    if heads[1]:
        outline = outline + _draw_head(tips[1], bases[1], heads[1].half_width)
    outline = outline + right[::-1]
    if heads[0]:
        outline = outline + _draw_head(tips[0], bases[0], heads[0].half_width)
    return _path(outline, close=True)


def _draw_outline(connector: ConnectorElement, shape: str, values: Mapping[str, str]) -> List[tuple]:
    line = max(connector.style.stroke_width, 0.0)
    arrows = (connector.start_arrow, connector.end_arrow)
    sizes = [6.0 if arrow is None or arrow.size is None else arrow.size for arrow in arrows]

    def flatten(radius: float) -> List[Point]:
        return flatten_path(connector.points, connector.curved, connector.bezier, radius)

    if shape == "arrow":
        head = Head(_ARROW_HEAD, _ARROW_HEAD / 2)
        return _draw_band([connector.points[0], connector.points[-1]], lambda _: _ARROW_WIDTH / 2, (None, head))
    if shape == "taperedarrow":
        widths = [max(style_number(values, name, size), 0) for name, size in (("startWidth", 12.0), ("endWidth", 2.0))]
        heads = []
        for arrow, size, width in zip(arrows, sizes, widths):
            # Of the other arrowheads only the size is kept
            ratio = 3 if arrow and arrow.type.lower().endswith("thin") else 2
            length = size + width * ratio / 2 + line
            notch = length / 4 if arrow and arrow.type.lower().startswith("classic") else 0.0
            heads.append(Head(length, length / ratio, notch) if arrow else None)
        start, end = widths
        return _draw_band(flatten(connector.corner_radius), lambda part: (start + (end - start) * part) / 2, tuple(heads))
    half = (style_number(values, "width", 4.0 if shape == "link" else 10.0) + max(line - 1, 0)) / 2
    points = flatten(half if connector.corner_radius else 0.0)
    if shape == "link":
        left, right = _offset(points, lambda _: half)
        return _path(left, close=False) + _path(right, close=False)
    start_head, end_head = (
        Head(3 * size, half + style_number(values, name, 20.0) / 2) if arrow else None
        for arrow, size, name in zip(arrows, sizes, ("startWidth", "endWidth"))
    )
    return _draw_band(points, lambda _: half, (start_head, end_head))


def widen(connector: ConnectorElement, shape: str, values: Mapping[str, str]) -> List[Element]:
    """
    Return what is drawn for a connector: itself, a shape instead of it, or two lines on top of each other.

    The fill of its style is the one of the wide part.
    """
    style, shape = connector.style, shape.lower()
    if shape in ("link", "flexarrow", "arrow", "taperedarrow"):
        commands = _draw_outline(connector, shape, values)
        xs = [command[1] for command in commands if len(command) > 1]
        ys = [command[2] for command in commands if len(command) > 1]
        x, y = min(xs), min(ys)
        commands = [(command[0], command[1] - x, command[2] - y) if len(command) > 1 else command for command in commands]
        part = VectorPart(
            commands, fill=None if shape == "link" else SHAPE_FILL, stroke=SHAPE_STROKE,
            stroke_width=style.stroke_width, dashed=bool(style.dash),
        )
        return [ShapeElement(
            id=connector.id, link=connector.link, x=x, y=y, w=max(max(xs) - x, 1.0), h=max(max(ys) - y, 1.0),
            parts=[part], style=style,
        )]
    fill, width = style.fill, style.stroke_width
    style.fill = style.gradient_color = style.fill_pattern = None
    outer, inner = width, 0.0
    if shape == "fillededge":
        inner = width - 2 if width >= 3 else 0.0
    elif shape == "pipe":
        inner = max(style_number(values, "width", 4.0), 0.0)
        outer = inner + 2 * width
    elif shape == "wire":
        inner = width
    if not inner:
        return [connector]
    top = replace(style, stroke=fill, stroke_width=inner, stroke_opacity=style.fill_opacity, shadow=None)
    connector.style = replace(
        style, stroke_width=outer, **({} if shape == "fillededge" else {"dash": None, "dash_pattern": []})
    )
    if fill is None:
        return [connector]
    return [connector, replace(connector, id=None, link=None, start_arrow=None, end_arrow=None, style=top)]
