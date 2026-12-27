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


# How far shapes are turned by their direction
_ANGLES = {"north": 270, "south": 90, "west": 180}


def turned_bounds(shape: Outline) -> Rect:
    """The bounds of a shape on the page, which are larger if it is rotated."""
    rotation = style_number(shape.style, "rotation", 0.0)
    b = shape.area
    corners = [(b.x, b.y), (b.right, b.y), (b.right, b.bottom), (b.x, b.bottom)]
    xs, ys = zip(*(rotate(corner, rotation, b.center) for corner in corners))
    return Rect(min(xs), min(ys), max(xs) - min(xs), max(ys) - min(ys)) if rotation % 180 else b


_KINDS = (
    "ellipse", "rhombus", "triangle", "parallelogram", "trapezoid", "hexagon", "step", "callout", "lifeline",
    "orthogonal",
)


def _outline_kind(shape: Outline) -> str:
    """
    rect, ellipse, rhombus, triangle, parallelogram, trapezoid, hexagon, step, callout, center (lines
    run to the center), orthogonal (a rectangle where lines never slant if possible), bar (lines run to
    the line in its middle) or lifeline (they run to the line below its head).
    """
    name = shape.style.get("perimeter")
    if name:
        kind = name.replace("Perimeter2", "").replace("Perimeter", "")
        if kind in ("none", "center"):
            return "center"
        if kind == "backbone":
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
    if direction in _ANGLES and kind != "rect":
        # The shape is laid out in the frame it has before it is turned
        center = b.center
        if direction != "west":
            b = Rect(center[0] - b.h / 2, center[1] - b.w / 2, b.h, b.w)
        corners = _corners(kind, {**style, "direction": "east"}, b)
        return [rotate(corner, _ANGLES[direction], center) for corner in corners]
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
    if kind == "hexagon":
        return [(b.x + cut, b.y), (b.right - cut, b.y), (b.right, cy),
                (b.right - cut, b.bottom), (b.x + cut, b.bottom), (b.x, cy)]
    return [(b.x, b.y), (b.right, b.y), (b.right, b.bottom), (b.x, b.bottom)]


def _callout(style: Mapping[str, str], b: Rect) -> Tuple[Rect, List[Point]]:
    """The body of a callout without its tail, and the corners of both together."""
    center, angle = b.center, _ANGLES.get(style.get("direction"), 0)
    frame = Rect(center[0] - b.h / 2, center[1] - b.w / 2, b.h, b.w) if angle % 180 else b
    tail = max(0.0, min(frame.h, shape_size("callout", style, "size")))
    left, tip = (
        frame.x + frame.w * max(0.0, min(1.0, shape_size("callout", style, name))) for name in ("position", "position2")
    )
    right = min(frame.right, left + max(0.0, min(frame.w, shape_size("callout", style, "base"))))
    level = frame.bottom - tail
    corners = [(frame.x, frame.y), (frame.right, frame.y), (frame.right, level), (right, level),
               (tip, frame.bottom), (left, level), (frame.x, level)]
    corners = [rotate(corner, angle, center) for corner in corners]
    xs, ys = zip(*(corners[index] for index in (0, 1, 2, 6)))
    return Rect(min(xs), min(ys), max(xs) - min(xs), max(ys) - min(ys)), corners


def _last_crossing(kind: str, corners: List[Point], b: Rect, origin: Point, towards: Point) -> Optional[Point]:
    """
    Where the line from the first point to the second one leaves the outline.

    Beyond the second point, draw.io only finds the outline of rectangles, ellipses, and the back of triangles.
    """
    dx, dy = towards[0] - origin[0], towards[1] - origin[1]
    if abs(dx) + abs(dy) < 1e-6:
        return None
    crossings = []
    if kind == "ellipse":
        cx, cy = b.center
        ux, uy, vx, vy = (origin[0] - cx) * 2 / b.w, (origin[1] - cy) * 2 / b.h, dx * 2 / b.w, dy * 2 / b.h
        q, p, r = vx * vx + vy * vy, ux * vx + uy * vy, ux * ux + uy * uy - 1
        if p * p - q * r >= 0:
            crossings.append((-p + math.sqrt(p * p - q * r)) / q)
    else:
        for index, (a, e) in enumerate(zip(corners, corners[1:] + corners[:1])):
            ex, ey, ax, ay = e[0] - a[0], e[1] - a[1], a[0] - origin[0], a[1] - origin[1]
            det = dx * ey - dy * ex
            if abs(det) > 1e-9 and -1e-9 <= (ax * dy - ay * dx) / det <= 1 + 1e-9:
                crossing = (ax * ey - ay * ex) / det
                beyond = kind == "rect" or (kind, index) == ("triangle", 2)
                if crossing >= -1e-9 and (beyond or crossing <= 1 + 1e-9):
                    crossings.append(crossing)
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
        # Its thickness is that of the line in the middle
        half = style_number(style, "strokeWidth", 1.0) / 2 - 1
        if "backboneSize" in style:
            half += style_number(style, "backboneSize", 0.0) / 2 - 1
        x, y = min(max(towards[0], bounds.x), bounds.right), min(max(towards[1], bounds.y), bounds.bottom)
        if style.get("direction") in ("north", "south"):
            x = center[0] + (half if towards[0] >= center[0] else -half - 1)
        else:
            y = center[1] + (half if towards[1] >= center[1] else -half - 1)
        point = (x, y)
        return rotate(mirror(point), rotation, center)
    if kind == "lifeline":
        head = min(max(shape_size("umllifeline", style, "size"), 0.0), bounds.h)
        point = (center[0], min(max(towards[1], bounds.y + head), bounds.bottom))
        return rotate(mirror(point), rotation, center)
    upright = orthogonal and rotation % 90 == 0
    if kind == "orthogonal":
        kind, upright = "rect", True
    if kind == "callout":
        body, corners = _callout(style, bounds)
        point = _aim("rect", _corners("rect", style, body), body, towards, upright) or body.center
        # Lines that do not slant also reach the tail
        tail = _aim(kind, corners, bounds, towards, True) if upright else None
        if tail and min(abs(tail[0] - towards[0]), abs(tail[1] - towards[1])) < 0.01:
            point = tail
    else:
        point = _aim(kind, _corners(kind, style, bounds), bounds, towards, upright)
    return rotate(mirror(point or center), rotation, center)


def _aim(kind: str, corners: List[Point], bounds: Rect, towards: Point, upright: bool) -> Optional[Point]:
    """
    Where a line that aims at the center of an outline ends, or None if it does not meet it.

    If upright, it stays horizontal or vertical if possible.
    """
    center = bounds.center
    (x, y), (cx, cy) = towards, center
    beside, level = not bounds.x <= x <= bounds.right, bounds.y <= y <= bounds.bottom

    def cross(origin: Point) -> Optional[Point]:
        return _last_crossing(kind, corners, bounds, origin, towards)

    if kind == "rect":
        hit = cross(center) if math.dist(center, towards) > 1e-6 else (bounds.right, cy)
        if not upright or hit is None:
            return hit
        hit_x, hit_y = (hit[0], y) if beside else (x, hit[1])
        return (min(max(x, bounds.x), bounds.right) if beside else hit_x,
                min(max(y, bounds.y), bounds.bottom) if beside or not level else hit_y)
    if kind == "ellipse":
        # draw.io drops the fractions of the direction
        dx, dy = math.trunc(x - cx), math.trunc(y - cy)
        if not dx:
            return (cx, bounds.bottom if dy > 0 else bounds.y) if dy else towards
        if upright and level:
            half = bounds.w / 2 * math.sqrt(max(0.0, 1 - ((y - cy) * 2 / bounds.h) ** 2))
            return (cx - half if x <= bounds.x else cx + half, y)
        if upright and not beside:
            half = bounds.h / 2 * math.sqrt(max(0.0, 1 - ((x - cx) * 2 / bounds.w) ** 2))
            return (x, cy - half if y <= bounds.y else cy + half)
        towards = (cx + dx, cy + dy)
        return cross(center)
    if kind == "rhombus":
        if abs(x - cx) < 1e-6:
            return (cx, bounds.y if y < cy else bounds.bottom)
        if abs(y - cy) < 1e-6:
            return (bounds.x if x < cx else bounds.right, cy)
    if kind in ("rhombus", "triangle"):
        origin = center
        if upright and (not beside or level):
            origin = (cx, y) if beside or (kind == "triangle" and level) else (x, cy)
        return cross(origin) or (origin if kind == "triangle" else None)
    if upright and beside:
        far = bounds.x - 1 if x > cx else bounds.right + 1
        origins = [(cx, y), (far, y), center]
    elif upright:
        origins = [(x, cy), center] if level else [(x, cy), (x, bounds.y - 1 if y > cy else bounds.bottom + 1), center]
    else:
        origins = [center]
    return next((point for point in map(cross, origins) if point), None)


def anchor_point(
    shape: Outline, rel_x: float, rel_y: float, dx: float = 0.0, dy: float = 0.0, on_outline: bool = True
) -> Point:
    """
    The fixed connection point of a shape (exitX, exitY, ...): fractions of its size plus an offset (px).

    Unless on_outline is off (exitPerimeter=0), the point is moved to the outline. draw.io does not
    mirror it then, not even for shapes that are, unless they have legacyAnchorPoints=0.
    """
    style = shape.style
    bounds = shape.area
    center = bounds.center
    direction = style.get("direction")
    flips = not on_outline or style.get("legacyAnchorPoints") == "0"
    flip_x, flip_y = (flips and style.get(name) == "1" for name in ("flipH", "flipV"))
    if direction in ("north", "south"):
        bounds = Rect(center[0] - bounds.h / 2, center[1] - bounds.w / 2, bounds.h, bounds.w)
        flip_x, flip_y = flip_y, flip_x
    x, y = bounds.x + rel_x * bounds.w + dx, bounds.y + rel_y * bounds.h + dy
    point = (2 * center[0] - x if flip_x else x, 2 * center[1] - y if flip_y else y)
    if style.get("anchorPointDirection") != "0":
        point = rotate(point, _ANGLES.get(direction, 0), center)
    rotation = style_number(style, "rotation", 0.0)
    point = rotate(point, rotation, center)
    return perimeter_point(shape, point) if on_outline else point
