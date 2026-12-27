"""
Draws lines as if by hand.

Newer versions of PowerPoint show them instead of the exact outline, which the shape keeps. Others show the exact one.
"""
import math
from typing import Callable, Dict, List, Sequence, Tuple

from lxml import etree as ET

from ..geom.units import px_to_emu
from ..model.intermediate import Style
from .xml import a

_NS_SKETCH = "http://schemas.microsoft.com/office/drawing/2018/sketchyshapes"
_URI = "{C807C97D-BFC1-408E-A445-0C87EB9F89A2}"

_OFFSET = 1.5  # How far (px) lines are off at most
_KAPPA = 0.5523  # Control points of a quarter of a circle, as a part of its radius

Point = Tuple[float, float]

# The start of a path, then the control points and end of each line or curve
Path = List[Tuple[Point, ...]]

_CURVES = {1: "lnTo", 2: "quadBezTo", 3: "cubicBezTo"}


class _Random:
    """Numbers that are the same in every conversion, and in the JavaScript version."""

    def __init__(self, seed: int):
        self.state = seed % 2147483646 + 1

    def next(self) -> float:
        """A number from -1 to 1."""
        self.state = self.state * 48271 % 2147483647
        return self.state / 2147483647 * 2 - 1


def _arc(x: float, y: float, dx: float, dy: float, turned: bool) -> Tuple[Point, ...]:
    """A quarter of an ellipse from a point. It starts to the side, or up or down if it is turned."""
    if turned:
        return (x, y + dy * _KAPPA), (x + dx * (1 - _KAPPA), y + dy), (x + dx, y + dy)
    return (x + dx * _KAPPA, y), (x + dx, y + dy * (1 - _KAPPA)), (x + dx, y + dy)


def _polygon(*points: Point) -> Path:
    return [(point,) for point in (*points, points[0])]


def _ellipse(w: float, h: float) -> Path:
    x, y = w / 2, h / 2
    return [((0.0, y),), _arc(0.0, y, x, -y, True), _arc(x, 0.0, x, y, False),
            _arc(w, y, -x, y, True), _arc(x, h, -x, -y, False)]


def _round_box(w: float, h: float, r: float) -> Path:
    return [
        ((0.0, r),), _arc(0.0, r, r, -r, True), ((w - r, 0.0),), _arc(w - r, 0.0, r, r, False),
        ((w, h - r),), _arc(w, h - r, -r, r, True), ((r, h),), _arc(r, h, -r, -r, False), ((0.0, r),),
    ]


def _elbow(w: float, h: float, corners: Sequence[float]) -> Path:
    """The path of an elbow connector. Its corners are at these parts of the width and height, in turn."""
    points = [(0.0, 0.0)]
    for index, part in enumerate(corners):
        points.append((points[-1][0], h * part) if index % 2 else (w * part, points[-1][1]))
    return [(point,) for point in points]


# Outlines of the shapes of PowerPoint, by their size and adjustments. Those of others stay exact
_OUTLINES: Dict[str, Callable[[float, float, List[float]], Path]] = {
    "rect": lambda w, h, _: _polygon((0.0, 0.0), (w, 0.0), (w, h), (0.0, h)),
    "ellipse": lambda w, h, _: _ellipse(w, h),
    "diamond": lambda w, h, _: _polygon((w / 2, 0.0), (w, h / 2), (w / 2, h), (0.0, h / 2)),
    "roundRect": lambda w, h, values: _round_box(w, h, min(w, h) * min(values[0], 0.5)),
    "triangle": lambda w, h, values: _polygon((w * values[0], 0.0), (w, h), (0.0, h)),
    "parallelogram": lambda w, h, values: _slanted(w, h, min(min(w, h) * values[0], w), False),
    "trapezoid": lambda w, h, values: _slanted(w, h, min(min(w, h) * values[0], w / 2), True),
    "hexagon": lambda w, h, values: _hexagon(w, h, min(min(w, h) * values[0], w / 2)),
    "line": lambda w, h, _: [((0.0, 0.0),), ((w, h),)],
    "bentConnector2": lambda w, h, _: _elbow(w, h, (1.0, 1.0)),
    "bentConnector3": lambda w, h, values: _elbow(w, h, (values[0], 1.0, 1.0)),
    "bentConnector4": lambda w, h, values: _elbow(w, h, (values[0], values[1], 1.0, 1.0)),
    "bentConnector5": lambda w, h, values: _elbow(w, h, (values[0], values[1], values[2], 1.0, 1.0)),
}
_DEFAULTS = {"roundRect": 0.16667, "triangle": 0.5, "parallelogram": 0.25, "trapezoid": 0.25, "hexagon": 0.25}


def _slanted(w: float, h: float, x: float, both: bool) -> Path:
    return _polygon((x, 0.0), (w - x if both else w, 0.0), (w if both else w - x, h), (0.0, h))


def _hexagon(w: float, h: float, x: float) -> Path:
    return _polygon((x, 0.0), (w - x, 0.0), (w, h / 2), (w - x, h), (x, h), (0.0, h / 2))


def _read_preset(preset: ET._Element, w: int, h: int) -> List[Path]:
    name = preset.get("prst")
    values = [int(guide.get("fmla")[4:]) / 100000 for guide in preset.iter(a("gd"))]
    outline = _OUTLINES.get(name)
    return [outline(w, h, [*values, _DEFAULTS.get(name, 0.5), 0.5, 0.5])] if outline else []


def _read_path(node: ET._Element) -> List[Path]:
    """The parts of a path of a freeform."""
    paths: List[Path] = []
    for command in node:
        points = tuple((float(point.get("x")), float(point.get("y"))) for point in command)
        if command.tag == a("moveTo"):
            paths.append([points])
        elif command.tag != a("close"):
            paths[-1].append(points)
        elif paths[-1][-1][-1] != paths[-1][0][0]:
            paths[-1].append(paths[-1][0])
    return [path for path in paths if len(path) > 1]


def _shake(path: Path, random: _Random, is_line: bool) -> List[Path]:
    """
    Draw a path by hand.

    Each side of a shape is a stroke of its own, so that they cross at the corners. Lines are one stroke, and
    keep their ends for the arrowheads.
    """
    strokes: List[Path] = [[path[0]]]
    limit = px_to_emu(_OFFSET)
    start = path[0][0]

    def move(point: Point, size: float) -> Point:
        return point[0] + random.next() * size, point[1] + random.next() * size

    for index, segment in enumerate(path[1:], 1):
        end = segment[-1]
        size = min(limit, math.sqrt((end[0] - start[0]) ** 2 + (end[1] - start[1]) ** 2) / 10)
        if len(segment) == 1:
            dx, dy = end[0] - start[0], end[1] - start[1]
            segment = (start[0] + dx * 0.3, start[1] + dy * 0.3), (start[0] + dx * 0.7, start[1] + dy * 0.7), end
        *controls, last = segment
        moved = [move(point, size) for point in controls]
        if not is_line:
            strokes.append([(move(start, size * 0.7),)])
        is_end = is_line and index == len(path) - 1
        strokes[-1].append((*moved, last if is_end else move(last, size * 0.7)))
        start = end
    return [stroke for stroke in strokes if len(stroke) > 1]


def _write_path(parent: ET._Element, paths: Sequence[Path], w: int, h: int, **attributes: str) -> None:
    node = ET.SubElement(parent, a("path"), w=str(w), h=str(h), **attributes)
    for start, *segments in paths:
        for tag, points in [("moveTo", start), *((_CURVES[len(segment)], segment) for segment in segments)]:
            command = ET.SubElement(node, a(tag))
            for x, y in points:
                ET.SubElement(command, a("pt"), x=str(math.floor(x + 0.5)), y=str(math.floor(y + 0.5)))


def sketch_line(shape, style: Style, is_line: bool = False) -> None:
    """Draw the outline of a python-pptx shape by hand, if its style says so. Its line has to be complete."""
    properties = shape._element.spPr
    preset, custom = properties.find(a("prstGeom")), properties.find(a("custGeom"))
    if not style.sketch or not style.stroke:
        return
    offset, extent = properties.find(a("xfrm"))
    w, h = int(extent.get("cx")), int(extent.get("cy"))
    # Areas to fill, and lines to draw
    areas: List[Path] = []
    lines: List[Path] = []
    if preset is not None:
        areas = lines = _read_preset(preset, w, h)
    else:
        for node in custom.iter(a("path")):
            paths = _read_path(node)
            areas = areas + (paths if node.get("fill") != "none" else [])
            lines = lines + (paths if node.get("stroke") != "0" else [])
    if not lines:
        return

    random = _Random(abs(int(offset.get("x"))) * 31 + abs(int(offset.get("y"))))
    extension = ET.SubElement(ET.SubElement(properties.find(a("ln")), a("extLst")), a("ext"), uri=_URI)
    sketch = ET.SubElement(
        extension, f"{{{_NS_SKETCH}}}lineSketchStyleProps", nsmap={"ask": _NS_SKETCH}, sd=str(random.state),
    )
    geometry = ET.SubElement(sketch, a("custGeom"))
    for tag in ("avLst", "gdLst", "ahLst", "cxnLst"):
        ET.SubElement(geometry, a(tag))
    ET.SubElement(geometry, a("rect"), l="0", t="0", r="r", b="b")
    path_list = ET.SubElement(geometry, a("pathLst"))
    if not is_line and areas:
        _write_path(path_list, areas, w, h, stroke="0")
    strokes = [stroke for _ in range(2) for path in lines for stroke in _shake(path, random, is_line)]
    _write_path(path_list, strokes, w, h, fill="none")
    kind = "lineSketchFreehand" if is_line else "lineSketchScribble"
    ET.SubElement(ET.SubElement(sketch, f"{{{_NS_SKETCH}}}type"), f"{{{_NS_SKETCH}}}{kind}")
