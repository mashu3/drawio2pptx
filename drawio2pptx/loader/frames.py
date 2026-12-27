"""
Boxes that PowerPoint has no shape for: glossy ones, those with a footer or a dot, and unusual swimlanes.
"""
import math
from typing import Callable, List, Mapping, Optional, Tuple

from ..data.shapes import corner_radius, style_number
from ..model.intermediate import GLASS_FILL, SHAPE_FILL, SHAPE_STROKE, VectorPart

# Control points of a cubic curve that is the same as a quadratic one
_TWO_THIRDS = 2 / 3


def _quad(x0: float, y0: float, x1: float, y1: float, x2: float, y2: float) -> tuple:
    return (
        "C", x0 + (x1 - x0) * _TWO_THIRDS, y0 + (y1 - y0) * _TWO_THIRDS,
        x2 + (x1 - x2) * _TWO_THIRDS, y2 + (y1 - y2) * _TWO_THIRDS, x2, y2,
    )


def arc(x: float, y: float, rx: float, ry: float, start: float, end: float) -> tuple:
    """A part of an ellipse around (x, y), at most a quarter. Angles in degrees, clockwise from the right."""
    a, b = math.radians(start), math.radians(end)
    k = 4 / 3 * math.tan((b - a) / 4)
    return (
        "C", x + rx * (math.cos(a) - k * math.sin(a)), y + ry * (math.sin(a) + k * math.cos(a)),
        x + rx * (math.cos(b) + k * math.sin(b)), y + ry * (math.sin(b) - k * math.cos(b)),
        x + rx * math.cos(b), y + ry * math.sin(b),
    )


def _outline(preset: str, w: float, h: float, r: float) -> List[tuple]:
    if preset == "ellipse":
        arcs = [arc(w / 2, h / 2, w / 2, h / 2, angle, angle + 90) for angle in (180, 270, 0, 90)]
        return [("M", 0.0, h / 2), *arcs, ("Z",)]
    if r <= 0:
        return [("M", 0.0, 0.0), ("L", w, 0.0), ("L", w, h), ("L", 0.0, h), ("Z",)]
    return [
        ("M", 0.0, r), arc(r, r, r, r, 180, 270), ("L", w - r, 0.0), arc(w - r, r, r, r, 270, 360),
        ("L", w, h - r), arc(w - r, h - r, r, r, 0, 90), ("L", r, h), arc(r, h - r, r, r, 90, 180), ("Z",),
    ]


def corner_box(
    x: float, y: float, w: float, h: float, outer_w: float, outer_h: float, r: float,
) -> List[tuple]:
    """A box within another one that has round corners. It is round where it fills one of them."""
    x1, y1 = x + w, y + h
    at_left, at_top, at_right, at_bottom = (abs(gap) < 0.01 for gap in (x, y, outer_w - x1, outer_h - y1))
    # Only sides with two round corners share their length
    r = max(min(r, w / 2 if at_left and at_right else w, h / 2 if at_top and at_bottom else h), 0.0)
    corners = [
        ((x, y), at_left and at_top, (x, y + r), (x + r, y + r), 180),
        ((x1, y), at_right and at_top, (x1 - r, y), (x1 - r, y + r), 270),
        ((x1, y1), at_right and at_bottom, (x1, y1 - r), (x1 - r, y1 - r), 0),
        ((x, y1), at_left and at_bottom, (x + r, y1), (x + r, y1 - r), 90),
    ]
    commands: List[tuple] = []
    for corner, is_round, start, center, angle in corners:
        op = "L" if commands else "M"
        if is_round and r:
            commands += [(op, *start), arc(*center, r, r, angle, angle + 90)]
        else:
            commands.append((op, *corner))
    return [*commands, ("Z",)]


def _shine(preset: str, w: float, h: float, r: float = 0.0) -> VectorPart:
    """The bright upper half of a glossy box. Its first point is at 40 % of the height."""
    level, x = 0.4 * h, 0.0
    if preset == "ellipse":
        angle = math.degrees(math.asin(0.2))
        top = [arc(w / 2, h / 2, w / 2, h / 2, 180 + angle, 270), arc(w / 2, h / 2, w / 2, h / 2, 270, 360 - angle)]
        x = w / 2 * (1 - math.cos(math.radians(angle)))
    else:
        r = min(r, level)
        top = [("L", 0.0, r), _quad(0.0, r, 0.0, 0.0, r, 0.0), ("L", w - r, 0.0), _quad(w - r, 0.0, w, 0.0, w, r),
               ("L", w, level)] if r > 0 else [("L", 0.0, 0.0), ("L", w, 0.0), ("L", w, level)]
    return VectorPart([("M", x, level), *top, _quad(w - x, level, w / 2, 0.7 * h, x, level), ("Z",)], fill=GLASS_FILL)


def _footer(w: float, h: float, size: float, r: float) -> List[tuple]:
    """The lowest part of a box with round corners."""
    x, y = min(w / 2, r), h - size
    if r <= 0:
        return [("M", 0.0, y), ("L", 0.0, h), ("L", w, h), ("L", w, y), ("Z",)]
    if size >= r:
        return [
            ("M", 0.0, y), ("L", 0.0, h - r), _quad(0.0, h - r, 0.0, h, x, h), ("L", w - x, h),
            _quad(w - x, h, w, h, w, h - r), ("L", w, y), ("Z",),
        ]
    # It starts within the corners
    share = 1 - math.sqrt(size / r)
    start, bend = x * share * share, x * share
    return [
        ("M", start, y), _quad(start, y, bend, h, x, h), ("L", w - x, h), _quad(w - x, h, w - bend, h, w - start, y),
        ("Z",),
    ]


def box_parts(
    preset: str, style: Mapping[str, str], w: float, h: float, stroke_width: float, has_fill: bool,
    parse_color: Callable[[Optional[str]], Optional[str]], is_box: bool,
) -> List[VectorPart]:
    """
    The parts of a rectangle, rounded rectangle or ellipse with glass=1, a footer or a dot in its center.

    The list is empty if it has nothing of that.

    Args:
        is_box: Whether it can have a footer
    """
    r = corner_radius(style, w, h) if preset == "roundRect" else 0.0
    parts = []
    footer = min(style_number(style, "footerSize", 0.0), h) if is_box else 0.0
    if footer > 0:
        color = parse_color(style.get("footerColor")) or SHAPE_STROKE
        parts.append(VectorPart(_footer(w, h, footer, r), color, color, stroke_width))
    radius = min(style_number(style, "centerRadius", 0.0), w / 2, h / 2) if preset == "ellipse" else 0.0
    if radius > 0:
        color = parse_color(style.get("centerColor")) or SHAPE_STROKE
        arcs = [arc(w / 2, h / 2, radius, radius, angle, angle + 90) for angle in (180, 270, 0, 90)]
        parts.append(VectorPart(
            [("M", w / 2 - radius, h / 2), *arcs, ("Z",)], color,
            SHAPE_STROKE if style.get("centerStroke") == "1" else None, stroke_width,
        ))
    if style.get("glass") == "1" and has_fill:
        parts.append(_shine(preset, w, h, r))
    return [VectorPart(_outline(preset, w, h, r), SHAPE_FILL, SHAPE_STROKE, stroke_width), *parts] if parts else []


def needs_parts(style: Mapping[str, str], has_fill: bool) -> bool:
    """Whether a swimlane has something that a rectangle with a colored header cannot show."""
    return (
        style.get("swimlaneHead") == "0" or style.get("swimlaneBody") == "0" or style.get("isCollection") == "1"
        or style.get("separatorColor", "none") != "none" or style_number(style, "footerSize", 0.0) > 0 or (style.get("glass") == "1" and has_fill)
    )


def headless_parts(style: Mapping[str, str], w: float, h: float, stroke_width: float) -> List[VectorPart]:
    """The parts of a swimlane without a header, of which the line at the top or all others can be hidden."""
    upright = style.get("horizontal", "1") != "0"
    corners = [(0.0, 0.0), (0.0, h), (w, h), (w, 0.0)] if upright else [(0.0, 0.0), (w, 0.0), (w, h), (0.0, h)]
    body, line = (
        [("L" if index else "M", *point) for index, point in enumerate(points)]
        for points in (corners, (corners[0], corners[-1]))
    )
    has_body = style.get("swimlaneBody") != "0"
    parts = [VectorPart(body, SHAPE_FILL, SHAPE_STROKE if has_body else None, stroke_width)]
    if style.get("swimlaneHead") != "0":
        parts.append(VectorPart(line, None, SHAPE_STROKE, stroke_width))
    return parts


def swimlane_parts(
    style: Mapping[str, str], w: float, h: float, header: float, body_fill: Optional[str],
    separator: Optional[str], stroke_width: float, has_fill: bool,
) -> List[VectorPart]:
    """The header, body and additional lines of a swimlane."""
    upright = style.get("horizontal", "1") != "0"  # The header is at the top
    width, height = (w, h) if upright else (h, w)
    header = min(header, height)

    def path(*points) -> List[tuple]:
        return [
            ("L" if index else "M", *(point if upright else point[::-1])) for index, point in enumerate(points)
        ]

    def line(*points, color: str = SHAPE_STROKE, dashed: bool = False) -> VectorPart:
        return VectorPart(path(*points), None, color, stroke_width, dashed)

    parts = [
        VectorPart(
            path((0.0, header), (0.0, end), (width, end), (width, header)), fill,
            None if style.get(key) == "0" else SHAPE_STROKE, stroke_width,
        )
        for end, fill, key in ((0.0, SHAPE_FILL, "swimlaneHead"), (height, body_fill, "swimlaneBody"))
    ]
    if style.get("swimlaneLine") != "0":
        parts.append(line((0.0, header), (width, header)))
    footer = min(style_number(style, "footerSize", 0.0), height - header)
    if footer > 0:
        end = height - footer
        box = path((0.0, end), (0.0, height), (width, height), (width, end))
        parts.append(VectorPart([*box, ("Z",)], SHAPE_FILL if has_fill else body_fill, SHAPE_STROKE, stroke_width))
    if separator:
        side = width if upright else 0.0
        parts.append(line((side, header), (side, height), color=separator, dashed=True))
    if style.get("isCollection") == "1":
        for offset in (-3.6, 0.0, 3.6):
            parts.append(VectorPart(
                [("M", w / 2 + offset, h - 12), ("L", w / 2 + offset, h)], None, SHAPE_STROKE, stroke_width
            ))
    if style.get("glass") == "1" and has_fill:
        parts.append(_shine("rect", w, header) if upright else _shine("rect", header, h))
    return parts


DIRECTION_ANGLES = {"south": 90, "west": 180, "north": 270}


def turned_size(style: Mapping[str, str], w: float, h: float) -> Tuple[float, float]:
    """The size of a shape before it is turned by its direction."""
    return (h, w) if style.get("direction") in ("north", "south") else (w, h)


def turn_box(
    style: Mapping[str, str], box: Tuple[float, float, float, float], w: float, h: float,
) -> Tuple[float, float, float, float]:
    """The place of a box within a shape of this size after it is turned by the direction of the shape."""
    x, y, width, height = box
    return {
        "south": (w - y - height, x, height, width),
        "west": (w - x - width, h - y - height, width, height),
        "north": (y, h - x - width, height, width),
    }.get(style.get("direction", ""), box)
