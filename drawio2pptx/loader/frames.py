"""
Boxes that PowerPoint has no shape for: glossy ones, and swimlanes that lack a part of their frame.
"""
import math
from typing import List, Mapping, Optional

from ..data.shapes import corner_radius
from ..model.intermediate import GLASS_FILL, SHAPE_FILL, SHAPE_STROKE, VectorPart

# Control points of a cubic curve that is the same as a quadratic one
_TWO_THIRDS = 2 / 3


def _quad(x0: float, y0: float, x1: float, y1: float, x2: float, y2: float) -> tuple:
    return (
        "C", x0 + (x1 - x0) * _TWO_THIRDS, y0 + (y1 - y0) * _TWO_THIRDS,
        x2 + (x1 - x2) * _TWO_THIRDS, y2 + (y1 - y2) * _TWO_THIRDS, x2, y2,
    )


def _arc(x: float, y: float, rx: float, ry: float, start: float, end: float) -> tuple:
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
        arcs = [_arc(w / 2, h / 2, w / 2, h / 2, angle, angle + 90) for angle in (180, 270, 0, 90)]
        return [("M", 0.0, h / 2), *arcs, ("Z",)]
    if r <= 0:
        return [("M", 0.0, 0.0), ("L", w, 0.0), ("L", w, h), ("L", 0.0, h), ("Z",)]
    return [
        ("M", 0.0, r), _arc(r, r, r, r, 180, 270), ("L", w - r, 0.0), _arc(w - r, r, r, r, 270, 360),
        ("L", w, h - r), _arc(w - r, h - r, r, r, 0, 90), ("L", r, h), _arc(r, h - r, r, r, 90, 180), ("Z",),
    ]


def _shine(preset: str, w: float, h: float, r: float = 0.0) -> VectorPart:
    """The bright upper half of a glossy box. Its first point is at 40 % of the height."""
    level, x = 0.4 * h, 0.0
    if preset == "ellipse":
        angle = math.degrees(math.asin(0.2))
        top = [_arc(w / 2, h / 2, w / 2, h / 2, 180 + angle, 270), _arc(w / 2, h / 2, w / 2, h / 2, 270, 360 - angle)]
        x = w / 2 * (1 - math.cos(math.radians(angle)))
    else:
        r = min(r, level)
        top = [("L", 0.0, r), _quad(0.0, r, 0.0, 0.0, r, 0.0), ("L", w - r, 0.0), _quad(w - r, 0.0, w, 0.0, w, r),
               ("L", w, level)] if r > 0 else [("L", 0.0, 0.0), ("L", w, 0.0), ("L", w, level)]
    return VectorPart([("M", x, level), *top, _quad(w - x, level, w / 2, 0.7 * h, x, level), ("Z",)], fill=GLASS_FILL)


def glossy_parts(preset: Optional[str], style: Mapping[str, str], w: float, h: float, stroke_width: float) -> List[VectorPart]:
    """The parts of a rectangle, rounded rectangle or ellipse with glass=1."""
    r = corner_radius(style, w, h) if preset == "roundRect" else 0.0
    return [
        VectorPart(_outline(preset, w, h, r), SHAPE_FILL, SHAPE_STROKE, stroke_width), _shine(preset, w, h, r),
    ]


def needs_parts(style: Mapping[str, str], has_fill: bool) -> bool:
    """Whether a swimlane has something that a rectangle with a colored header cannot show."""
    return (
        style.get("swimlaneHead") == "0" or style.get("swimlaneBody") == "0" or style.get("isCollection") == "1"
        or style.get("separatorColor", "none") != "none" or (style.get("glass") == "1" and has_fill)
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
