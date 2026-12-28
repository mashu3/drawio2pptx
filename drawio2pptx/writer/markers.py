"""
Arrowheads that PowerPoint does not have for lines. They are drawn as shapes.
"""
from dataclasses import dataclass
from typing import Dict, List, Optional, Tuple

from ..data.lines import DEFAULT_ARROW_SIZE
from ..model.intermediate import SHAPE_FILL, SHAPE_STROKE, Arrow, Style, VectorPart
from .shape_ids import add_group
from .vector_shape import add_vector_part
from .xml import set_shadow

Point = Tuple[float, float]
Commands = List[tuple]

# How far a tip has to be moved back (in line widths) so that its outline ends where the connector ends
_ARROW_TIP = 1.118
_DIAMOND_TIP = 0.7071
_THIN_DIAMOND_TIP = 0.9862

# Distance of the control points of a Bezier curve that is a quarter of a circle
_ARC = 0.5523


@dataclass
class Marker:
    """
    An arrowhead. Its points count from the end of the connector: how far back along the line, and how far
    to the side of it.
    """
    parts: List[Tuple[Commands, Optional[str]]]  # Paths and their fill
    cut: float = 0.0  # How much shorter the line has to be


def _path(*points: Point, close: bool = False) -> Commands:
    commands: Commands = [("M" if index == 0 else "L", *point) for index, point in enumerate(points)]
    return commands + [("Z",)] if close else commands


def _bar(back: float, half: float) -> Commands:
    return _path((back, -half), (back, half))


def _classic(tip: float, length: float, half: float) -> Commands:
    return _path((tip, 0.0), (tip + length, -half), (tip + length * 0.75, 0.0), (tip + length, half), close=True)


def _triangle(tip: float, length: float, half: float) -> Commands:
    return _path((tip, 0.0), (tip + length, -half), (tip + length, half), close=True)


def _diamond(tip: float, length: float, half: float) -> Commands:
    middle = tip + length / 2
    return _path((tip, 0.0), (middle, -half), (tip + length, 0.0), (middle, half), close=True)


def _circle(center: float, radius: float) -> Commands:
    arc = radius * _ARC
    front, back = center - radius, center + radius
    return [
        ("M", front, 0.0),
        ("C", front, arc, center - arc, radius, center, radius),
        ("C", center + arc, radius, back, arc, back, 0.0),
        ("C", back, -arc, center + arc, -radius, center, -radius),
        ("C", center - arc, -radius, front, -arc, front, 0.0),
        ("Z",),
    ]


def _bowl(half: float, control: float) -> Commands:
    """A curve around the end of the line."""
    return [
        ("M", 0.0, -half),
        ("C", control, -half, half, -control, half, 0.0),
        ("C", half, control, control, half, 0.0, half),
    ]


def find_marker(arrow: Arrow, stroke_width: float, at_start: bool) -> Optional[Marker]:
    """Return the shape of an arrowhead, or None if draw.io has no such arrowhead."""
    size = max(DEFAULT_ARROW_SIZE if arrow.size is None else arrow.size, 1.0)
    name = arrow.type.lower()
    length = size + stroke_width
    wide = length + 1
    half = wide / 2
    side = -0.5 if at_start else 0.5  # Of arrowheads with one half only
    tip = _ARROW_TIP * stroke_width
    diamond_tip = _DIAMOND_TIP * stroke_width
    thin_diamond_tip = _THIN_DIAMOND_TIP * stroke_width

    closed: Dict[str, Tuple[Commands, float]] = {
        "classic": (_classic(tip, length, length / 2), tip + length * 0.75),
        "classicthin": (_classic(tip, length, length / 3), tip + length * 0.75),
        "block": (_triangle(tip, length, length / 2), tip + length),
        "blockthin": (_triangle(tip, length, length / 3), tip + length),
        "doubleblock": (
            _triangle(tip, length, length / 2) + _triangle(tip + length, length, length / 2), tip + length * 2,
        ),
        "async": (_path((tip, 0), (tip + length, side * length), (tip + length, 0), close=True), tip + length),
        "diamond": (_diamond(diamond_tip, length, length / 2), diamond_tip + length),
        "diamondthin": (_diamond(thin_diamond_tip, length, length / 3.4), thin_diamond_tip + length),
        "mermaidextension": (_triangle(0, length, length * 6 / 17), length),
        "mermaiddiamond": (_diamond(0, length, length * 6 / 17), length),
        "box": (_path((0, -half), (0, half), (wide, half), (wide, -half), close=True), wide),
        "oval": (_circle(0, size / 2), size / 2),
        "circle": (_circle(length, length), length * 2),
        "circleplus": (
            _circle(length, length) + _path((0, 0), (length * 2, 0)) + _bar(length, length), length * 2,
        ),
    }
    if name in closed:
        commands, cut = closed[name]
        return Marker([(commands, SHAPE_FILL if arrow.filled else None)], cut)

    if name in ("open", "openthin"):
        spread = length / (3 if name == "openthin" else 2)
        return Marker([(_path((tip + length, -spread), (tip, 0.0), (tip + length, spread)), None)], tip * 2)

    slash = _path((half, -half), (wide + half, half))
    fork = _path((0, -half), (wide, 0), (0, half))
    dot = _circle(half, size / 2)
    lines: Dict[str, Commands] = {
        "dash": slash,
        "cross": slash + _path((half, half), (wide + half, -half)),
        "basedash": _bar(0, half),
        "openasync": _path((0, 0), (length, side * length)),
        "erone": _bar(half, half),
        "ermandone": _bar(half, half) + _bar(wide, half),
        "ermany": fork,
        "eronetomany": fork + _bar(wide, half),
        "sysmlx": _path((-half, -half), (half, half)) + _path((-half, half), (half, -half)),
        "sysmlpackcont": _bar(half, half) + dot,
        "sysmlreqint": dot,
        "sysmlprovint": _bowl(half, half * _ARC),
    }
    if name in lines:
        return Marker([(lines[name], None)])
    if name == "halfcircle":
        return Marker([(_bowl(wide, wide * 2 / 3), None)], wide)

    if name in ("erzerotomany", "erzerotoone", "manyoptional"):
        circle = _circle(wide * 1.5, size / 2)
        mark = _bar(half, half) if name == "erzerotoone" else fork
        if arrow.filled and name != "manyoptional":
            return Marker([(circle, "FFFFFF"), (mark, None)])  # The line ends behind the circle
        mark = mark + _path((wide, 0), (0, 0))
        cut = wide * 2 - stroke_width / 2
        if arrow.filled:
            return Marker([(circle, SHAPE_FILL), (mark, None)], cut)
        return Marker([(circle + mark, None)], cut)

    if name == "sysmlfound":
        return Marker([(dot, SHAPE_FILL)])
    if name == "sysmllost":
        return Marker([(_path((wide + half, -half), (half, 0), (wide + half, half)), None), (dot, SHAPE_FILL)])
    return None


def add_marker(
    shapes, name: str, arrow: Arrow, marker: Marker, end: Point, direction: Point, style: Style
) -> None:
    """Draw an arrowhead at the end of a line with the given direction (a vector of length 1)."""
    (x, y), (dx, dy) = end, direction

    def place(command: tuple) -> tuple:
        op, *values = command
        moved: List[float] = []
        for back, side in zip(values[::2], values[1::2]):
            moved += (x - back * dx + side * dy, y - back * dy - side * dx)
        return (op, *moved)

    paths = [([place(command) for command in commands], fill) for commands, fill in marker.parts]
    xs = [value for commands, _ in paths for command in commands for value in command[1::2]]
    ys = [value for commands, _ in paths for command in commands for value in command[2::2]]
    left, top = min(xs), min(ys)
    w, h = max(xs) - left, max(ys) - top

    if len(paths) > 1:
        group, shapes = add_group(shapes)
        group.name = name
    for index, (commands, fill) in enumerate(paths):
        moved = [
            (op, *(value - (top if position % 2 else left) for position, value in enumerate(values)))
            for op, *values in commands
        ]
        part = VectorPart(moved, fill=fill, stroke=SHAPE_STROKE, stroke_width=style.stroke_width)
        painted = Style(
            fill=arrow.fill or style.stroke, fill_pattern=arrow.pattern, stroke=arrow.stroke or style.stroke,
            fill_opacity=style.stroke_opacity if arrow.fill_opacity is None else arrow.fill_opacity,
            stroke_opacity=style.stroke_opacity,
        )
        shape = add_vector_part(shapes, part, painted, left, top, w, h)
        shape.name = f"{name}:{index}" if len(paths) > 1 else name
        set_shadow(shape, None)
