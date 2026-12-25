"""
Points on the outline of a shape, where connectors start and end.
"""
import math
from typing import List, Mapping, NamedTuple, Optional, Sequence, Tuple

from ..data.shapes import shape_size, slant_size, style_number
from .polyline import middle_of

Point = Tuple[float, float]


class Rect(NamedTuple):
    """Bounds of a shape (px)."""

    x: float
    y: float
    w: float
    h: float

    @property
    def right(self) -> float:
        return self.x + self.w

    @property
    def bottom(self) -> float:
        return self.y + self.h

    @property
    def center(self) -> Point:
        return (self.x + self.w / 2, self.y + self.h / 2)

    def grow(self, by: float) -> "Rect":
        return Rect(self.x - by, self.y - by, self.w + 2 * by, self.h + 2 * by)


class Outline(NamedTuple):
    """What the ends of connectors depend on: the bounds of a shape, its type and its draw.io style."""

    area: Rect
    shape_type: str = "rectangle"
    style: Mapping[str, str] = {}
    line: Tuple[Point, ...] = ()  # The path of a connector that others end at. They end at its middle


def outline_of_line(points: Sequence[Point]) -> Outline:
    """The outline of a connector, for connectors that end at it."""
    xs, ys = [x for x, _ in points], [y for _, y in points]
    return Outline(Rect(min(xs), min(ys), max(xs) - min(xs), max(ys) - min(ys)), line=tuple(points))


def rotate(point: Point, degrees: float, center: Point) -> Point:
    """Rotate a point clockwise (y points down) around a center."""
    if degrees % 360 == 0:
        return point
    cos, sin = math.cos(math.radians(degrees)), math.sin(math.radians(degrees))
    dx, dy = point[0] - center[0], point[1] - center[1]
    return (center[0] + dx * cos - dy * sin, center[1] + dx * sin + dy * cos)


_KINDS = (
    "ellipse", "rhombus", "triangle", "parallelogram", "trapezoid", "hexagon", "step", "callout", "lifeline",
)


def _outline_kind(shape: Outline) -> str:
    """
    rect, ellipse, rhombus, triangle, parallelogram, trapezoid, hexagon, step, callout, center (lines
    run to the center), bar (lines run to the nearest point, as for the bars of a sequence diagram)
    or lifeline (they run to the line below its head).
    """
    name = shape.style.get("perimeter")
    if name:
        kind = name.replace("Perimeter2", "").replace("Perimeter", "")
        if kind in ("none", "center"):
            return "center"
        if kind in ("orthogonal", "backbone"):
            return "bar"
        return kind if kind in _KINDS else "rect"
    shape_type = shape.shape_type.lower()
    if "parallelogram" in shape_type or shape_type.endswith("data"):
        return "parallelogram"
    if "rhombus" in shape_type:
        return "rhombus"
    if shape_type == "triangle":
        return "triangle"
    if "ellipse" in shape_type or "circle" in shape_type:
        return "ellipse"
    return "rect"


def _corners(kind: str, style: Mapping[str, str], b: Rect) -> List[Point]:
    direction = style.get("direction")
    if direction in ("north", "south", "west") and kind != "rect":
        # The shape is laid out in the frame it has before it is turned
        center = b.center
        if direction != "west":
            b = Rect(center[0] - b.h / 2, center[1] - b.w / 2, b.h, b.w)
        angle = {"north": 270, "south": 90, "west": 180}[direction]
        return [rotate(corner, angle, center) for corner in _corners(kind, {**style, "direction": "east"}, b)]
    cx, cy = b.center
    if kind == "rhombus":
        return [(cx, b.y), (b.right, cy), (cx, b.bottom), (b.x, cy)]
    if kind == "triangle":
        return [(b.x, b.y), (b.right, cy), (b.x, b.bottom)]
    cut = slant_size(kind, style, b.w)
    if kind == "parallelogram":
        return [(b.x + cut, b.y), (b.right, b.y), (b.right - cut, b.bottom), (b.x, b.bottom)]
    if kind == "trapezoid":
        return [(b.x + cut, b.y), (b.right - cut, b.y), (b.right, b.bottom), (b.x, b.bottom)]
    if kind == "step":
        return [(b.x, b.y), (b.right - cut, b.y), (b.right, cy),
                (b.right - cut, b.bottom), (b.x, b.bottom), (b.x + cut, cy)]
    if kind == "callout":
        b = Rect(b.x, b.y, b.w, b.h - max(0.0, min(b.h, shape_size("callout", style, "size"))))
    if kind == "hexagon":
        return [(b.x + cut, b.y), (b.right - cut, b.y), (b.right, cy),
                (b.right - cut, b.bottom), (b.x + cut, b.bottom), (b.x, cy)]
    return [(b.x, b.y), (b.right, b.y), (b.right, b.bottom), (b.x, b.bottom)]


def _last_crossing(kind: str, style: Mapping[str, str], b: Rect, origin: Point, towards: Point) -> Optional[Point]:
    """Where the line through two points leaves the outline, in the direction of the second one."""
    dx, dy = towards[0] - origin[0], towards[1] - origin[1]
    crossings = []
    if kind == "ellipse":
        cx, cy = b.center
        ux, uy, vx, vy = (origin[0] - cx) * 2 / b.w, (origin[1] - cy) * 2 / b.h, dx * 2 / b.w, dy * 2 / b.h
        q, p, r = vx * vx + vy * vy, ux * vx + uy * vy, ux * ux + uy * uy - 1
        if p * p - q * r >= 0:
            crossings.append((-p + math.sqrt(p * p - q * r)) / q)
    else:
        corners = _corners(kind, style, b)
        for a, e in zip(corners, corners[1:] + corners[:1]):
            ex, ey, ax, ay = e[0] - a[0], e[1] - a[1], a[0] - origin[0], a[1] - origin[1]
            det = dx * ey - dy * ex
            if abs(det) > 1e-9 and -1e-9 <= (ax * dy - ay * dx) / det <= 1 + 1e-9:
                crossings.append((ax * ey - ay * ex) / det)
    if not crossings:
        return None
    t = max(crossings)
    return (origin[0] + t * dx, origin[1] + t * dy)


def perimeter_point(shape: Outline, towards: Point, orthogonal: bool = False, spacing: float = 0.0) -> Point:
    """
    Where a line that comes from the point "towards" ends at a shape.

    The line aims at the center of the shape. If orthogonal, it stays horizontal or vertical as
    long as it hits the shape that way.
    """
    if shape.line:
        return middle_of(shape.line)
    bounds = shape.area
    center = bounds.center
    kind = _outline_kind(shape)
    if kind == "center" or bounds.w <= 0 or bounds.h <= 0:
        return center
    style = shape.style
    rotation = style_number(style, "rotation", 0.0)
    towards = rotate(towards, -rotation, center)
    mirror_x, mirror_y = style.get("flipH") == "1", style.get("flipV") == "1"

    def mirror(point: Point) -> Point:
        return (2 * center[0] - point[0] if mirror_x else point[0], 2 * center[1] - point[1] if mirror_y else point[1])

    towards = mirror(towards)
    bounds = bounds.grow(spacing + style_number(style, "perimeterSpacing", 0.0))
    if kind == "bar":
        point = (min(max(towards[0], bounds.x), bounds.right), min(max(towards[1], bounds.y), bounds.bottom))
        return rotate(mirror(point), rotation, center)
    if kind == "lifeline":
        head = min(max(shape_size("umllifeline", style, "size"), 0.0), bounds.h)
        point = (center[0], min(max(towards[1], bounds.y + head), bounds.bottom))
        return rotate(mirror(point), rotation, center)
    origin = center
    if orthogonal and rotation % 90 == 0:
        if bounds.x <= towards[0] <= bounds.right:
            origin = (towards[0], center[1])
        elif bounds.y <= towards[1] <= bounds.bottom:
            origin = (center[0], towards[1])
        elif kind == "rect":
            corner = (min(max(towards[0], bounds.x), bounds.right), min(max(towards[1], bounds.y), bounds.bottom))
            return rotate(mirror(corner), rotation, center)
    if math.dist(origin, towards) < 1e-6:
        towards = (origin[0] + 1, origin[1]) if origin[0] == center[0] else (origin[0], origin[1] + 1)
    point = _last_crossing(kind, style, bounds, origin, towards) or center
    return rotate(mirror(point), rotation, center)


def anchor_point(
    shape: Outline, rel_x: float, rel_y: float, dx: float = 0.0, dy: float = 0.0, on_outline: bool = True
) -> Point:
    """
    The fixed connection point of a shape (exitX, exitY, ...): fractions of its size plus an offset (px).

    Unless on_outline is off (exitPerimeter=0), the point is moved to the outline.
    """
    style = shape.style
    bounds = shape.area
    center = bounds.center
    direction = style.get("direction")
    flip_x, flip_y = style.get("flipH") == "1", style.get("flipV") == "1"
    if direction in ("north", "south"):
        bounds = Rect(center[0] - bounds.h / 2, center[1] - bounds.w / 2, bounds.h, bounds.w)
        flip_x, flip_y = flip_y, flip_x
    x, y = bounds.x + rel_x * bounds.w + dx, bounds.y + rel_y * bounds.h + dy
    point = (2 * center[0] - x if flip_x else x, 2 * center[1] - y if flip_y else y)
    if style.get("anchorPointDirection") != "0":
        point = rotate(point, {"north": 270, "west": 180, "south": 90}.get(direction, 0), center)
    rotation = style_number(style, "rotation", 0.0)
    point = rotate(point, rotation, center)
    return perimeter_point(shape, point) if on_outline else point
