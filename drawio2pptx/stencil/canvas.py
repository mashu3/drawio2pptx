"""
Collects what is drawn on a canvas as vector parts (px coordinates relative to the shape).
"""
import math
import re
from dataclasses import dataclass, replace
from typing import List, Mapping, Optional, Tuple

from PIL import ImageColor

from ..data.shapes import style_number
from ..fonts import DRAWIO_DEFAULT_FONT_FAMILY, text_width
from ..model.intermediate import SHAPE_FILL, SHAPE_STROKE, Gradient, Label, TextParagraph, TextRun, VectorPart
from .winding import flatten, split_for_even_odd

_DIRECTION_ANGLE = {"south": 90, "west": 180, "north": 270}
_DIRECTIONS = ("east", "south", "west", "north")  # Clockwise
_QUARTERS = {0: (1, 0), 90: (0, 1), 180: (-1, 0), 270: (0, -1)}  # Exact cosine and sine
_KAPPA = 0.5522847498
_MAX_PARTS = 5000  # Of an icon. The rest is left out
_MASK_SIZE = 256
_LINE_HEIGHT = 1.2
BOLD, ITALIC, UNDERLINE, STRIKE = 1, 2, 4, 8


def _turn(x: float, y: float, angle: float) -> Tuple[float, float]:
    """Turn a vector clockwise (degrees)."""
    radians = math.radians(angle)
    cos, sin = _QUARTERS.get(angle % 360) or (math.cos(radians), math.sin(radians))
    return x * cos - y * sin, x * sin + y * cos


def hex_color(value: Optional[str]) -> Optional[str]:
    """Return RRGGBB for a CSS color, or None."""
    try:
        return "%02X%02X%02X" % ImageColor.getrgb((value or "").strip())[:3]
    except ValueError:
        return None


def _clean(text: str) -> str:
    """Leave out characters that XML does not allow."""
    joined = text.encode("utf-16", "surrogatepass").decode("utf-16", "ignore")
    return re.sub("[\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]", "", joined)


def _arc_to_curves(
    x0: float, y0: float, rx: float, ry: float, rotation: float,
    large_arc: bool, sweep: bool, x: float, y: float,
) -> List[tuple]:
    """Convert an SVG arc to Bezier curves (SVG 1.1, appendix F.6)."""
    rx, ry = abs(rx), abs(ry)
    if (x0, y0) == (x, y):
        return []
    if rx == 0 or ry == 0:
        return [("L", x, y)]
    phi = math.radians(rotation)
    cos_phi, sin_phi = math.cos(phi), math.sin(phi)
    dx, dy = (x0 - x) / 2, (y0 - y) / 2
    x1 = cos_phi * dx + sin_phi * dy
    y1 = -sin_phi * dx + cos_phi * dy
    scale = (x1 / rx) ** 2 + (y1 / ry) ** 2
    if scale > 1:
        rx *= math.sqrt(scale)
        ry *= math.sqrt(scale)
    denominator = (rx * y1) ** 2 + (ry * x1) ** 2
    factor = math.sqrt(max(0.0, ((rx * ry) ** 2 - denominator) / denominator))
    if large_arc == sweep:
        factor = -factor
    cxp, cyp = factor * rx * y1 / ry, -factor * ry * x1 / rx
    cx = cos_phi * cxp - sin_phi * cyp + (x0 + x) / 2
    cy = sin_phi * cxp + cos_phi * cyp + (y0 + y) / 2
    start = math.atan2((y1 - cyp) / ry, (x1 - cxp) / rx)
    delta = math.atan2((-y1 - cyp) / ry, (-x1 - cxp) / rx) - start
    if sweep and delta < 0:
        delta += 2 * math.pi
    elif not sweep and delta > 0:
        delta -= 2 * math.pi
    count = max(1, math.ceil(abs(delta) / (math.pi / 2) - 1e-9))
    step = delta / count
    handle = 4 / 3 * math.tan(step / 4)

    def point(ux: float, uy: float) -> Tuple[float, float]:
        return (cx + rx * ux * cos_phi - ry * uy * sin_phi, cy + rx * ux * sin_phi + ry * uy * cos_phi)

    curves = []
    for i in range(count):
        a, b = start + i * step, start + (i + 1) * step
        c1 = point(math.cos(a) - handle * math.sin(a), math.sin(a) + handle * math.cos(a))
        c2 = point(math.cos(b) + handle * math.sin(b), math.sin(b) - handle * math.cos(b))
        end = (x, y) if i == count - 1 else point(math.cos(b), math.sin(b))
        curves.append(("C", *c1, *c2, *end))
    return curves


def rect_commands(x: float, y: float, w: float, h: float) -> List[tuple]:
    return [("M", x, y), ("L", x + w, y), ("L", x + w, y + h), ("L", x, y + h), ("Z",)]


def _round_rect_commands(x: float, y: float, w: float, h: float, rx: float, ry: float) -> List[tuple]:
    kx, ky = rx * (1 - _KAPPA), ry * (1 - _KAPPA)
    right, bottom = x + w, y + h
    return [
        ("M", x + rx, y), ("L", right - rx, y), ("C", right - kx, y, right, y + ky, right, y + ry),
        ("L", right, bottom - ry), ("C", right, bottom - ky, right - kx, bottom, right - rx, bottom),
        ("L", x + rx, bottom), ("C", x + kx, bottom, x, bottom - ky, x, bottom - ry),
        ("L", x, y + ry), ("C", x, y + ky, x + kx, y, x + rx, y), ("Z",),
    ]


def _ellipse_commands(x: float, y: float, w: float, h: float) -> List[tuple]:
    rx, ry = w / 2, h / 2
    cx, cy = x + rx, y + ry
    kx, ky = rx * _KAPPA, ry * _KAPPA
    return [
        ("M", x, cy), ("C", x, cy - ky, cx - kx, y, cx, y),
        ("C", cx + kx, y, x + w, cy - ky, x + w, cy),
        ("C", x + w, cy + ky, cx + kx, y + h, cx, y + h),
        ("C", cx - kx, y + h, x, cy + ky, x, cy), ("Z",),
    ]


@dataclass
class PaintState:
    """How the next path or text is painted."""
    fill: Optional[str] = None
    stroke: Optional[str] = None
    stroke_width: float = 1.0
    dashed: bool = False
    alpha: float = 1.0
    fill_alpha: float = 1.0
    stroke_alpha: float = 1.0
    gradient: Optional[Gradient] = None
    font_color: Optional[str] = None
    font_family: Optional[str] = None
    font_size: float = 11.0
    font_style: int = 0
    dx: float = 0.0  # Where the origin was moved to
    dy: float = 0.0
    direction: str = ""  # Of the stencils that are part of the drawing


class Canvas:
    """Draws on a shape of the given size, which can be turned by its direction."""

    def __init__(self, style: Mapping[str, str], x: float, y: float, w: float, h: float):
        self.style = style
        self.parts: List[VectorPart] = []
        self.texts: List[Label] = []
        self.commands: List[tuple] = []
        self.position = self._start = (0.0, 0.0)
        self._is_open = False
        self.angle = _DIRECTION_ANGLE.get(style.get("direction", ""), 0)
        self.center = (x + w / 2, y + h / 2)
        # What is turned by 90 degrees is laid out in swapped bounds and then rotated.
        self.is_sideways = self.angle in (90, 270)
        if self.is_sideways:
            x, y, w, h = x + (w - h) / 2, y + (h - w) / 2, h, w
        self.x, self.y, self.w, self.h = x, y, w, h
        self.state = PaintState(
            SHAPE_FILL, SHAPE_STROKE, style_number(style, "strokeWidth", 1.0), style.get("dashed") == "1",
        )
        self.saved: List[PaintState] = []
        self._opacity = min(max(style_number(style, "opacity", 100.0) / 100, 0.0), 1.0)

    def set_alpha(self, alpha: float) -> None:
        """Set the opacity. As in draw.io, it replaces the one of the shape, which parts are multiplied with later."""
        self.state.alpha = alpha / self._opacity if self._opacity else 0.0

    def begin(self) -> None:
        self.commands = []
        self._start = self.position
        self._is_open = False

    def move(self, x: float, y: float) -> None:
        self._start = self.position = (x, y)
        self._is_open = False

    def _add(self, commands: List[tuple]) -> None:
        # draw.io may go on drawing after "close" without a new "move". PowerPoint hides the
        # whole shape in that case, so every outline has to begin with its own "M".
        if not commands:
            return
        if not self._is_open:
            self._start = self.position
            self.commands.append(("M", *self._start))
            self._is_open = True
        self.commands.extend(commands)
        self.position = commands[-1][-2:]

    def line(self, x: float, y: float) -> None:
        self._add([("L", x, y)])

    def curve(self, *values: float) -> None:
        self._add([("C", *values)])

    def quad(self, x1: float, y1: float, x: float, y: float) -> None:
        px, py = self.position
        self._add([(
            "C", px + (x1 - px) * 2 / 3, py + (y1 - py) * 2 / 3, x + (x1 - x) * 2 / 3, y + (y1 - y) * 2 / 3, x, y,
        )])

    def arc(self, rx: float, ry: float, rotation: float, large: bool, sweep: bool, x: float, y: float) -> None:
        self._add(_arc_to_curves(*self.position, rx, ry, rotation, large, sweep, x, y))

    def close(self) -> None:
        if self._is_open:
            self.commands.append(("Z",))
            self.position = self._start
            self._is_open = False

    def rect(self, x: float, y: float, w: float, h: float) -> None:
        self.commands = rect_commands(x, y, w, h)

    def round_rect(self, x: float, y: float, w: float, h: float, rx: float, ry: float) -> None:
        self.commands = _round_rect_commands(x, y, w, h, min(rx, w / 2), min(ry, h / 2))

    def ellipse(self, x: float, y: float, w: float, h: float) -> None:
        self.commands = _ellipse_commands(x, y, w, h)

    def text(
        self, text: str, x: float, y: float, align: str = "left", vertical_align: str = "top",
        rotation: float = 0.0,
    ) -> None:
        """Write text. The position is the one of its left or right end or its middle, which it is turned around."""
        state, size = self.state, self.state.font_size
        text = _clean(text)
        if not text.strip() or not size > 0:
            return
        flags = state.font_style
        lines = text.split("\n")
        w = max(text_width(line, size, bool(flags & BOLD)) for line in lines)
        h = len(lines) * size * _LINE_HEIGHT
        dx = {"center": w / 2, "right": w}.get(align, 0.0)
        dy = {"middle": h / 2, "bottom": h}.get(vertical_align, 0.0)
        offset_x, offset_y = _turn(w / 2 - dx, h / 2 - dy, rotation)
        run = dict(
            font_family=state.font_family or DRAWIO_DEFAULT_FONT_FAMILY, font_size=size, font_color=state.font_color,
            bold=bool(flags & BOLD), italic=bool(flags & ITALIC), underline=bool(flags & UNDERLINE),
            strike=bool(flags & STRIKE),
        )
        self._add_text(Label(
            [
                TextParagraph([TextRun(line, **run)], align if align in ("left", "right") else "center")
                for line in lines
            ],
            w=w, h=h, inside=False, word_wrap=False, opacity=state.alpha * self._opacity,
        ), x + offset_x, y + offset_y, rotation)

    def _add_text(self, text: Label, cx: float, cy: float, rotation: float) -> None:
        """Add a text with this center. Its size is the one before it is turned."""
        _, cx, cy = self._rotate([("M", cx, cy)])[0]
        rotation = (rotation + self.angle) % 360
        text.vertical = rotation == 270
        text.rotation = 0.0 if text.vertical else rotation
        if text.vertical:
            text.w, text.h = text.h, text.w
        text.x, text.y = cx - text.w / 2, cy - text.h / 2
        self.texts.append(text)

    def include(self, other: "Canvas", stroke_width: Optional[float] = None) -> None:
        """Add what was drawn on another canvas."""
        for part in other.parts:
            part.commands = self._rotate(part.commands)
            if stroke_width is not None:
                part.stroke_width = stroke_width
            self.parts.append(part)
        for text in other.texts:
            center = text.x + text.w / 2, text.y + text.h / 2
            if text.vertical:
                text.w, text.h = text.h, text.w
            self._add_text(text, *center, 270.0 if text.vertical else text.rotation)

    def save(self) -> None:
        self.saved.append(replace(self.state))

    def restore(self) -> None:
        if self.saved:
            self.state = self.saved.pop()

    def _turn_gradient(self) -> Optional[Gradient]:
        """The gradient for an outline that is already turned."""
        gradient = self.state.gradient
        if gradient is None:
            return None
        turned = _DIRECTIONS[(_DIRECTIONS.index(gradient.direction) + self.angle // 90) % 4]
        return replace(gradient, direction=turned)

    def paint(self, use_fill: bool, use_stroke: bool) -> None:
        state = self.state
        fill = state.fill if use_fill else None
        stroke = state.stroke if use_stroke else None
        if self.commands and (fill or stroke) and len(self.parts) < _MAX_PARTS:
            commands = self._rotate(self.commands)
            outline = VectorPart(
                commands=commands,
                fill=fill,
                stroke=stroke,
                stroke_width=state.stroke_width,
                dashed=state.dashed,
                fill_alpha=state.alpha * state.fill_alpha,
                stroke_alpha=state.alpha * state.stroke_alpha,
                gradient=self._turn_gradient() if fill else None,
            )
            areas = split_for_even_odd(outline.commands) if fill else []
            if len(areas) > 1:
                self.parts += [replace(outline, commands=area, stroke=None) for area in areas]
                outline.fill = outline.gradient = None
            if outline.fill or outline.stroke:
                self.parts.append(outline)
        self.begin()

    def _rotate(self, commands: List[tuple]) -> List[tuple]:
        if not self.angle:
            return commands
        cos, sin = {90: (0, 1), 180: (-1, 0), 270: (0, -1)}[self.angle]
        cx, cy = self.center
        rotated = []
        for op, *values in commands:
            points = []
            for px, py in zip(values[::2], values[1::2]):
                dx, dy = px - cx, py - cy
                points += [cx + dx * cos - dy * sin, cy + dx * sin + dy * cos]
            rotated.append((op, *points))
        return rotated


def _fill_mask(commands: List[tuple], x: float, y: float, scale: float) -> List[int]:
    """The area filled by a path, with holes, on a grid: a number for each row, with a bit for each column."""
    crossings: List[List[float]] = [[] for _ in range(_MASK_SIZE)]
    for outline in flatten(commands):
        points = [((px - x) * scale - 0.5, (py - y) * scale - 0.5) for px, py in outline]
        for (x1, y1), (x2, y2) in zip(points, points[1:] + points[:1]):
            low, high = min(y1, y2), max(y1, y2)
            for row in range(max(math.ceil(low), 0), min(math.ceil(high), _MASK_SIZE)):
                crossings[row].append(x1 + (row - y1) * (x2 - x1) / (y2 - y1))
    mask = []
    for row in crossings:
        bits = 0
        for crossing in row:
            # Flip everything left of each crossing. What is flipped an odd number of times is inside
            bits ^= (1 << min(max(math.ceil(crossing), 0), _MASK_SIZE)) - 1
        mask.append(bits)
    return mask


def _line_mask(commands: List[tuple], x: float, y: float, scale: float) -> List[int]:
    """The cells of the grid that the line along a path goes through."""
    mask = [0] * _MASK_SIZE
    for outline in flatten(commands, shortest=2):
        points = [((px - x) * scale, (py - y) * scale) for px, py in outline]
        for (x1, y1), (x2, y2) in zip(points, points[1:]):
            count = min(max(math.ceil(2 * max(abs(x2 - x1), abs(y2 - y1))), 1), 4 * _MASK_SIZE)
            for step in range(count + 1):
                column, row = (math.floor(a + (b - a) * step / count) for a, b in ((x1, x2), (y1, y2)))
                if 0 <= column < _MASK_SIZE and 0 <= row < _MASK_SIZE:
                    mask[row] |= 1 << column
    return mask


def _shrink(mask: List[int]) -> List[int]:
    """Leave out the cells at the edge of an area."""
    above, below = [0] + mask[:-1], mask[1:] + [0]
    return [row & row << 1 & row >> 1 & up & down for row, up, down in zip(mask, above, below)]


_MAX_MERGED = 2000  # Parts of an icon. Comparing more takes too long


def merge(parts: List[VectorPart], x: float, y: float, w: float, h: float) -> List[VectorPart]:
    """
    Join neighboring parts that are painted alike, so an icon needs fewer shapes.

    Overlapping areas would cancel out within one path, so overlapping parts stay separate. So do areas that hide
    the line of an earlier part.
    """
    merged: List[VectorPart] = []
    covered: List[int] = []
    lines: List[int] = []
    scale = _MASK_SIZE / (max(w, h) or 1)
    for index, part in enumerate(parts):
        alike = bool(merged) and merged[-1].same_paint(part)
        if index >= _MAX_MERGED or not alike and not (index + 1 < len(parts) and part.same_paint(parts[index + 1])):
            merged.append(part)
            continue
        mask = _fill_mask(part.commands, x, y, scale) if part.fill else []
        line = _line_mask(part.commands, x, y, scale) if part.fill and part.stroke else []
        if alike and not any(old & new for old, new in zip(covered + lines, mask + _shrink(mask))):
            merged[-1].commands.extend(part.commands)
            covered = [old | new for old, new in zip(covered, mask)]
            lines = [old | new for old, new in zip(lines, line)]
        else:
            merged.append(part)
            covered, lines = mask, line
    return merged
