"""
Connectors that draw.io draws wider than a line: links, block arrows, tapered lines, wedges, flashes, pipes and wires.
"""
import math
from dataclasses import replace
from typing import Callable, List, Mapping, NamedTuple, Optional, Tuple

from ..data.lines import DEFAULT_ARROW_SIZE
from ..data.shapes import style_number
from ..geom.arrowheads import find_marker, place_marker
from ..geom.polyline import cut_start, flatten_path
from ..model.intermediate import SHAPE_FILL, SHAPE_STROKE, ConnectorElement, Element, ShapeElement, VectorPart

Point = Tuple[float, float]

# Of the plain arrow: width of the line, and width and length of the head
_ARROW_WIDTH = 10.0
_ARROW_HEAD = 30.0

# Drawn as a shape instead of a line
_SHAPES = (
    "link", "flexarrow", "arrow", "taperedarrow", "mxgraph.networks.comm_link_edge",
    "mxgraph.arrows2.wedgearrow", "mxgraph.arrows2.wedgearrowdashed", "mxgraph.arrows2.wedgearrowdashed2",
)
_NOT_FILLED = ("link", "mxgraph.arrows2.wedgearrowdashed", "mxgraph.arrows2.wedgearrowdashed2")
# How far the tips of arrowheads are from the end of a line, in line widths
_TIPS = {
    "classic": 1.118, "classicthin": 1.118, "block": 1.118, "blockthin": 1.118, "doubleblock": 1.118, "async": 1.118,
    "open": 1.118, "openthin": 1.118, "diamond": 0.7071, "diamondthin": 0.9862,
}
# Arrowheads that a tapered line is one shape with, unless they are hollow or have a color of their own. Some grow
# with the width of the line, which are this many times longer than half as wide
_MERGED = ("classic", "classicthin", "block", "blockthin", "diamond", "diamondthin", "doubleblock", "box")
_LENGTHS = {"classic": 2, "block": 2, "classicthin": 3, "blockthin": 3}
_MOST_STEPS = 1000  # of a dashed wedge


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


def _draw_flash(start: Point, end: Point) -> List[tuple]:
    """A lightning flash between two points."""
    dx, dy = end[0] - start[0], end[1] - start[1]
    # How far its corners are along and beside the line, as parts of its length
    corners = [(0.05, 0.0), (0.59, -0.09), (0.53, 0.03), (0.95, 0.0), (0.41, 0.09), (0.47, -0.03)]
    return _path(
        [(start[0] + dx * along - dy * beside, start[1] + dy * along + dx * beside) for along, beside in corners],
        close=True,
    )


def _draw_wedge(start: Point, end: Point, half_width: float, steps: int) -> List[tuple]:
    """A wedge that ends in a point, or the lines across it if there are steps."""
    nx, ny = _normal(start, end)
    if not steps:
        sides = [(start[0] + nx * by, start[1] + ny * by) for by in (-half_width, half_width)]
        return _path([*sides, end], close=True)
    commands = []
    for step in range(steps + 1):
        x, y = _towards(start, end, math.dist(start, end) * step / steps)
        # draw.io draws a short line at the end, too
        half = half_width * (1 - (step if step < steps else 0.98 * step) / steps)
        commands += _path([(x - nx * half, y - ny * half), (x + nx * half, y + ny * half)], close=False)
    return commands


def _draw_outline(connector: ConnectorElement, shape: str, values: Mapping[str, str]) -> List[tuple]:
    line = max(connector.style.stroke_width, 0.0)
    arrows = (connector.start_arrow, connector.end_arrow)
    sizes = [6.0 if arrow is None or arrow.size is None else arrow.size for arrow in arrows]

    if shape == "arrow":
        head = Head(_ARROW_HEAD, _ARROW_HEAD / 2)
        return _draw_band([connector.points[0], connector.points[-1]], lambda _: _ARROW_WIDTH / 2, (None, head))
    ends = connector.points[0], connector.points[-1]
    if shape.endswith("comm_link_edge"):
        return _draw_flash(*ends)
    if "wedgearrow" in shape:
        steps = 8 if shape.endswith("dashed") else 0
        if shape.endswith("dashed2"):
            size = style_number(values, "stepSize", 10.0)
            steps = min(int(math.dist(*ends) / size), _MOST_STEPS) if size > 0 else 0
            if not steps:
                return _path([ends[0], ends[0]], close=False)
        return _draw_wedge(*ends, max(style_number(values, "startWidth", 20.0), 0.0), steps)
    half = (style_number(values, "width", 4.0 if shape == "link" else 10.0) + max(line - 1, 0)) / 2
    points = flatten_path(
        connector.points, connector.curved, connector.bezier, half if connector.corner_radius else 0.0,
    )
    if shape == "link":
        left, right = _offset(points, lambda _: half)
        return _path(left, close=False) + _path(right, close=False)
    start_head, end_head = (
        Head(3 * size, half + style_number(values, name, 20.0) / 2) if arrow else None
        for arrow, size, name in zip(arrows, sizes, ("startWidth", "endWidth"))
    )
    return _draw_band(points, lambda _: half, (start_head, end_head))


def _draw_tapered(connector: ConnectorElement, values: Mapping[str, str]) -> List[VectorPart]:
    """A line that gets thinner, and those of its arrowheads that are shapes of their own."""
    line = max(connector.style.stroke_width, 0.0)
    widths = [max(style_number(values, name, size), 0) for name, size in (("startWidth", 12.0), ("endWidth", 2.0))]
    points = list(connector.points)
    heads: List[Optional[Head]] = []
    merged: List[tuple] = []
    parts: List[VectorPart] = []
    for name, arrow, width in zip(("start", "end"), (connector.start_arrow, connector.end_arrow), widths):
        heads.append(None)
        length = math.dist(points[0], points[1])
        if arrow and length > 0:
            size = DEFAULT_ARROW_SIZE if arrow.size is None else arrow.size
            kind, own_color = arrow.type.lower(), values.get(f"{name}FillColor")
            is_merged = kind in _MERGED and values.get(f"{name}Fill") != "0" and not own_color
            if is_merged and kind in _LENGTHS:
                head = size + width * _LENGTHS[kind] / 2 + line
                heads[-1] = Head(head, head / _LENGTHS[kind], head / 4 if kind.startswith("classic") else 0.0)
                points = cut_start(points, _TIPS[kind] * line)
            else:
                marker = find_marker(replace(arrow, size=size + width), line, name == "start")
                if marker:
                    direction = ((points[0][0] - points[1][0]) / length, (points[0][1] - points[1][1]) / length)
                    for commands, fill in place_marker(marker, points[0], direction):
                        if is_merged:
                            merged += commands
                            continue
                        if fill == SHAPE_FILL and own_color:
                            fill = arrow.fill or SHAPE_STROKE
                        parts.append(VectorPart(
                            commands, fill=fill, stroke=SHAPE_STROKE, stroke_width=connector.style.stroke_width,
                            pattern=arrow.pattern if fill else None,
                        ))
                    points = cut_start(points, marker.cut)
        points = points[::-1]  # The first point is now the end, and the start again after the second turn
    start, end = widths
    band = _draw_band(
        flatten_path(points, connector.curved, connector.bezier, connector.corner_radius),
        lambda part: (start + (end - start) * part) / 2, tuple(heads),
    )
    return [VectorPart(
        band + merged, fill=SHAPE_FILL, stroke=SHAPE_STROKE, stroke_width=connector.style.stroke_width,
        dashed=bool(connector.style.dash),
    ), *parts]


def _outline_arrows(back: ConnectorElement, front: ConnectorElement) -> None:
    """Give two lines on top of each other the same arrowheads, of which the one in front has a thinner line."""
    thinner = back.style.stroke_width - front.style.stroke_width
    points = list(back.points)
    for name in ("start_arrow", "end_arrow"):
        arrow = getattr(back, name)
        if arrow:
            # With their own colors, they are drawn as shapes. Their tips are further back the wider the line is
            size = DEFAULT_ARROW_SIZE if arrow.size is None else arrow.size
            setattr(front, name, replace(
                arrow, size=size if arrow.type.lower() == "oval" else size + thinner,  # Ovals do not grow with the line
                fill=front.style.stroke, stroke=front.style.stroke,
            ))
            setattr(back, name, replace(arrow, fill=back.style.stroke, stroke=back.style.stroke))
            points = cut_start(points, _TIPS.get(arrow.type.lower(), 0.0) * thinner)
        points.reverse()  # The first point is now the end, and the start again after the second turn
    front.points = points


def widen(connector: ConnectorElement, shape: str, values: Mapping[str, str]) -> List[Element]:
    """
    Return what is drawn for a connector: itself, a shape instead of it, or two lines on top of each other.

    Nothing is drawn if it has no length.

    The fill of its style is the one of the wide part.
    """
    style, shape = connector.style, shape.lower()
    if all(math.dist(connector.points[0], point) < 1 for point in connector.points):
        return []
    if shape in _SHAPES:
        parts = _draw_tapered(connector, values) if shape == "taperedarrow" else [VectorPart(
            _draw_outline(connector, shape, values), fill=None if shape in _NOT_FILLED else SHAPE_FILL,
            stroke=SHAPE_STROKE, stroke_width=style.stroke_width, dashed=bool(style.dash),
        )]
        commands = [command for part in parts for command in part.commands]
        xs = [value for command in commands for value in command[1::2]]
        ys = [value for command in commands for value in command[2::2]]
        x, y = min(xs), min(ys)
        for part in parts:
            part.commands = [
                (op, *(value - (y if index % 2 else x) for index, value in enumerate(values)))
                for op, *values in part.commands
            ]
        return [ShapeElement(
            id=connector.id, link=connector.link, x=x, y=y, w=max(max(xs) - x, 1.0), h=max(max(ys) - y, 1.0),
            parts=parts, style=style,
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
    front = replace(connector, id=None, link=None, start_arrow=None, end_arrow=None, style=top)
    if shape == "fillededge":
        top.stroke_opacity = style.stroke_opacity
        front.id = f"{connector.id}-fill"
        _outline_arrows(connector, front)
    return [connector, front]
