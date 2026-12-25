"""
Converts draw.io stencils into vector parts (px coordinates relative to the shape).

Follows the drawing rules of draw.io's mxStencil.js. The AWS and Kubernetes
shapes that draw.io composes in code are handled by ``COMPOSITES``.
"""
import math
from dataclasses import replace
from typing import Callable, Dict, List, Mapping, Optional, Tuple

from lxml import etree as ET
from PIL import ImageColor

from ..data.shapes import style_number
from ..model.intermediate import SHAPE_FILL, SHAPE_STROKE, VectorPart
from .winding import flatten, split_for_even_odd

FindStencil = Callable[[Optional[str]], Optional[ET._Element]]
Icons = Mapping[str, ET._Element]  # Stencils that are part of another one
_DIRECTION_ANGLE = {"south": 90, "west": 180, "north": 270}
_KAPPA = 0.5522847498
_MASK_SIZE = 256


def _number(element: ET._Element, name: str, default: float = 0.0) -> float:
    try:
        return float(element.get(name))
    except (TypeError, ValueError):
        return default


def _hex_color(value: Optional[str]) -> Optional[str]:
    """Return RRGGBB for a CSS color, or None."""
    try:
        return "%02X%02X%02X" % ImageColor.getrgb((value or "").strip())[:3]
    except ValueError:
        return None


_SHAPE_COLORS = {"fill": SHAPE_FILL, "fillColor": SHAPE_FILL, "stroke": SHAPE_STROKE, "strokeColor": SHAPE_STROKE}


def _resolve_color(element: ET._Element, style: Mapping[str, str]) -> Optional[str]:
    value = (element.get("color") or "").strip()
    if value in _SHAPE_COLORS:
        return _SHAPE_COLORS[value]
    if value.lower() == "none":
        return None
    if _hex_color(value):
        return _hex_color(value)
    # Any other value names a style key, with an optional default color.
    fallback = "#ffffff" if element.tag == "fillcolor" else "#000000"
    styled = style.get(value) or element.get("default")
    if styled == "default":
        styled = element.get("default") or fallback
    if styled is None or styled.lower() == "none":
        return None
    if styled in _SHAPE_COLORS:
        return _SHAPE_COLORS[styled]
    return _hex_color(styled) or _hex_color(fallback)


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


def _round_rect_commands(x: float, y: float, w: float, h: float, r: float) -> List[tuple]:
    k = r * (1 - _KAPPA)
    right, bottom = x + w, y + h
    return [
        ("M", x + r, y), ("L", right - r, y), ("C", right - k, y, right, y + k, right, y + r),
        ("L", right, bottom - r), ("C", right, bottom - k, right - k, bottom, right - r, bottom),
        ("L", x + r, bottom), ("C", x + k, bottom, x, bottom - k, x, bottom - r),
        ("L", x, y + r), ("C", x, y + k, x + k, y, x + r, y), ("Z",),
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


class _StencilPainter:
    """Runs the drawing instructions of one stencil."""

    def __init__(
        self, stencil: ET._Element, style: Mapping[str, str],
        x: float, y: float, w: float, h: float,
        fill: Optional[str], stroke: Optional[str], stroke_width: float, icons: Icons,
    ):
        self.style = style
        self.icons = icons
        self.parts: List[VectorPart] = []
        self.commands: List[tuple] = []
        self.position = (0.0, 0.0)
        direction = style.get("direction", "")
        self.angle = _DIRECTION_ANGLE.get(direction, 0)
        self.center = (x + w / 2, y + h / 2)
        # A stencil turned by 90 degrees is laid out in swapped bounds and then rotated.
        if self.angle in (90, 270):
            x, y, w, h = x + (w - h) / 2, y + (h - w) / 2, h, w
        w0, h0 = _number(stencil, "w", 100) or 100, _number(stencil, "h", 100) or 100
        self.sx, self.sy = w / w0, h / h0
        self.x0, self.y0 = x, y
        if stencil.get("aspect") == "fixed":
            self.sx = self.sy = min(self.sx, self.sy)
            self.x0 += (w - w0 * self.sx) / 2
            self.y0 += (h - h0 * self.sy) / 2
        self.scale = min(self.sx, self.sy)
        if stencil.get("strokewidth") != "inherit":
            stroke_width = _number(stencil, "strokewidth", 1) * self.scale
        self.state = {
            "fill": fill, "stroke": stroke, "stroke_width": stroke_width, "dashed": style.get("dashed") == "1",
            "alpha": 1.0, "fill_alpha": 1.0, "stroke_alpha": 1.0,
        }
        self.saved: List[dict] = []

    def point(self, element: ET._Element, suffix: str = "") -> Tuple[float, float]:
        return (
            self.x0 + _number(element, "x" + suffix) * self.sx,
            self.y0 + _number(element, "y" + suffix) * self.sy,
        )

    def paint(self, section: Optional[ET._Element]) -> None:
        for element in section if section is not None else ():
            handler = getattr(self, "_do_" + str(element.tag).replace("-", "_"), None)
            if handler:
                handler(element)

    def _add_path_commands(self, path: ET._Element) -> None:
        # draw.io may go on drawing after "close" without a new "move". PowerPoint hides the
        # whole shape in that case, so every outline has to begin with its own "M".
        start = self.position
        is_open = False
        for element in path:
            tag = element.tag
            if tag == "close":
                if is_open:
                    self.commands.append(("Z",))
                    self.position = start
                    is_open = False
                continue
            if tag == "move":
                start = self.position = self.point(element)
                is_open = False
                continue
            elif tag == "line":
                command = [("L", *self.point(element))]
            elif tag == "curve":
                command = [("C", *self.point(element, "1"), *self.point(element, "2"), *self.point(element, "3"))]
            elif tag == "quad":
                (px, py), (qx, qy), (ex, ey) = self.position, self.point(element, "1"), self.point(element, "2")
                command = [(
                    "C", px + (qx - px) * 2 / 3, py + (qy - py) * 2 / 3,
                    ex + (qx - ex) * 2 / 3, ey + (qy - ey) * 2 / 3, ex, ey,
                )]
            elif tag == "arc":
                command = _arc_to_curves(
                    *self.position, _number(element, "rx") * self.sx, _number(element, "ry") * self.sy,
                    _number(element, "x-axis-rotation"), _number(element, "large-arc-flag") != 0,
                    _number(element, "sweep-flag") != 0, *self.point(element),
                )
            else:
                continue
            if not command:
                continue
            if not is_open:
                start = self.position
                self.commands.append(("M", *start))
                is_open = True
            self.commands.extend(command)
            self.position = command[-1][-2:]

    def _do_path(self, element: ET._Element) -> None:
        self.commands = []
        self._add_path_commands(element)

    def _bounds(self, element: ET._Element) -> Tuple[float, float, float, float]:
        return (*self.point(element), _number(element, "w") * self.sx, _number(element, "h") * self.sy)

    def _do_rect(self, element: ET._Element) -> None:
        self.commands = rect_commands(*self._bounds(element))

    def _do_roundrect(self, element: ET._Element) -> None:
        x, y, w, h = self._bounds(element)
        radius = min(w, h) * (_number(element, "arcsize") or 15) / 100
        self.commands = _round_rect_commands(x, y, w, h, min(radius, w / 2, h / 2))

    def _do_ellipse(self, element: ET._Element) -> None:
        self.commands = _ellipse_commands(*self._bounds(element))

    def _finish(self, use_fill: bool, use_stroke: bool) -> None:
        state = self.state
        fill = state["fill"] if use_fill else None
        stroke = state["stroke"] if use_stroke else None
        if self.commands and (fill or stroke):
            outline = VectorPart(
                commands=self._rotate(self.commands),
                fill=fill,
                stroke=stroke,
                stroke_width=state["stroke_width"],
                dashed=state["dashed"],
                fill_alpha=state["alpha"] * state["fill_alpha"],
                stroke_alpha=state["alpha"] * state["stroke_alpha"],
            )
            areas = split_for_even_odd(outline.commands) if fill else []
            if len(areas) > 1:
                self.parts += [replace(outline, commands=area, stroke=None) for area in areas]
                outline.fill = None
            if outline.fill or outline.stroke:
                self.parts.append(outline)
        self.commands = []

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

    def _do_include_shape(self, element: ET._Element) -> None:
        """Draw another stencil with the current colors."""
        stencil = self.icons.get(element.get("name") or "")
        if stencil is None:
            return
        style = {key: value for key, value in self.style.items() if key != "direction"}
        painter = _StencilPainter(stencil, style, *self._bounds(element), None, None, 1.0, self.icons)
        own_width = painter.state["stroke_width"]
        painter.state = dict(self.state)
        if stencil.get("strokewidth") != "inherit":
            painter.state["stroke_width"] = own_width
        painter.paint(stencil.find("background"))
        painter.paint(stencil.find("foreground"))
        for part in painter.parts:
            part.commands = self._rotate(part.commands)
            if element.get("strokewidth"):
                part.stroke_width = _number(element, "strokewidth", 1)
            self.parts.append(part)

    def _do_fill(self, _: ET._Element) -> None:
        self._finish(True, False)

    def _do_stroke(self, _: ET._Element) -> None:
        self._finish(False, True)

    def _do_fillstroke(self, _: ET._Element) -> None:
        self._finish(True, True)

    def _do_save(self, _: ET._Element) -> None:
        self.saved.append(dict(self.state))

    def _do_restore(self, _: ET._Element) -> None:
        if self.saved:
            self.state = self.saved.pop()

    def _do_fillcolor(self, element: ET._Element) -> None:
        self.state["fill"] = _resolve_color(element, self.style)

    def _do_strokecolor(self, element: ET._Element) -> None:
        self.state["stroke"] = _resolve_color(element, self.style)

    def _do_strokewidth(self, element: ET._Element) -> None:
        scale = 1 if element.get("fixed") == "1" else self.scale
        self.state["stroke_width"] = _number(element, "width", 1) * scale

    def _do_dashed(self, element: ET._Element) -> None:
        self.state["dashed"] = _number(element, "dashed") == 1

    def _do_alpha(self, element: ET._Element) -> None:
        self.state["alpha"] = _number(element, "alpha", 1)

    def _do_fillalpha(self, element: ET._Element) -> None:
        self.state["fill_alpha"] = _number(element, "alpha", 1)

    def _do_strokealpha(self, element: ET._Element) -> None:
        self.state["stroke_alpha"] = _number(element, "alpha", 1)


def draw_stencil(
    stencil: ET._Element, style: Mapping[str, str],
    x: float, y: float, w: float, h: float,
    fill: Optional[str] = SHAPE_FILL, stroke: Optional[str] = SHAPE_STROKE, icons: Optional[Icons] = None,
) -> List[VectorPart]:
    """Draw a stencil into the given bounds."""
    painter = _StencilPainter(
        stencil, style, x, y, w, h, fill, stroke, style_number(style, "strokeWidth", 1.0), icons or {}
    )
    painter.paint(stencil.find("background"))
    painter.paint(stencil.find("foreground"))
    return _merge(painter.parts, x, y, w, h)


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


def _merge(parts: List[VectorPart], x: float, y: float, w: float, h: float) -> List[VectorPart]:
    """
    Join neighboring parts that are painted alike, so an icon needs fewer shapes.

    Overlapping areas would cancel out within one path, so overlapping parts stay separate.
    """
    merged: List[VectorPart] = []
    covered: List[int] = []
    scale = _MASK_SIZE / (max(w, h) or 1)
    for index, part in enumerate(parts):
        alike = bool(merged) and merged[-1].same_paint(part)
        if not alike and not (index + 1 < len(parts) and part.same_paint(parts[index + 1])):
            merged.append(part)
            continue
        mask = _fill_mask(part.commands, x, y, scale) if part.fill else []
        if alike and not any(old & new for old, new in zip(covered, mask)):
            merged[-1].commands.extend(part.commands)
            covered = [old | new for old, new in zip(covered, mask)]
        else:
            merged.append(part)
            covered = mask
    return merged


def _draw_glyph(
    find: FindStencil, name: Optional[str], style: Mapping[str, str],
    x: float, y: float, size_w: float, size_h: float, color: Optional[str] = SHAPE_STROKE,
) -> List[VectorPart]:
    stencil = find(name)
    if stencil is None:
        return []
    return draw_stencil(stencil, style, x, y, size_w, size_h, fill=color, stroke=None)


def _background(w: float, h: float, stroke: Optional[str], fill: Optional[str] = SHAPE_FILL) -> VectorPart:
    return VectorPart(commands=rect_commands(0, 0, w, h), fill=fill, stroke=stroke)


def _resource_icon(find: FindStencil, style: Mapping[str, str], w: float, h: float) -> List[VectorPart]:
    glyph = _draw_glyph(find, style.get("resIcon"), style, w * 0.1, h * 0.1, w * 0.8, h * 0.8)
    return [_background(w, h, None), *glyph]


def _product_icon(find: FindStencil, style: Mapping[str, str], w: float, h: float) -> List[VectorPart]:
    inner = VectorPart(commands=rect_commands(1, 1, w - 2, w - 2), fill=SHAPE_FILL)
    offset, size = 1 + w * 0.15, w * 0.7 - 2
    glyph = _draw_glyph(find, style.get("prIcon"), style, offset, offset, size, size)
    return [_background(w, h, None, fill=SHAPE_STROKE), inner, *glyph]


def _group(find: FindStencil, style: Mapping[str, str], w: float, h: float, centered: bool = False) -> List[VectorPart]:
    size = style_number(style, "grIconSize", 25.0)
    frame = _background(w, h, SHAPE_STROKE if style.get("grStroke", "1") == "1" else None)
    frame.stroke_width = style_number(style, "strokeWidth", 1.0)
    frame.dashed = style.get("dashed") == "1"
    x = (w - size) / 2 if centered else 0
    return [frame, *_draw_glyph(find, style.get("grIcon"), style, x, 0, size, size)]


def _group_center(find: FindStencil, style: Mapping[str, str], w: float, h: float) -> List[VectorPart]:
    return _group(find, style, w, h, centered=True)


def _group2(find: FindStencil, style: Mapping[str, str], w: float, h: float) -> List[VectorPart]:
    size = style_number(style, "grIconSize", 25.0)
    badge = VectorPart(commands=rect_commands(0, 0, size, size), fill=SHAPE_STROKE)
    glyph = _draw_glyph(find, style.get("grIcon"), style, size * 0.1, size * 0.1, size * 0.8, size * 0.8, "FFFFFF")
    return [*_group({}.get, {**style, "grStroke": "1"}, w, h), badge, *glyph]


# Where the glyph of Kubernetes icons is: x (from the center), y, width and height, as parts of the size
_KUBERNETES_GLYPH = (-0.3, 0.2, 0.6, 0.6)
_KUBERNETES_GLYPHS = {
    "cm": (-0.3, 0.25, 0.6, 0.5), "c_role": (-0.25, 0.2, 0.5, 0.6), "crb": (-0.25, 0.3, 0.5, 0.3),
    "crd": (-0.25, 0.2, 0.6, 0.6), "deploy": (-0.27, 0.25, 0.6, 0.55), "hpa": (-0.4, 0.1, 0.8, 0.8),
}


def _kubernetes_frame(find: FindStencil, style: Mapping[str, str], w: float, h: float) -> List[VectorPart]:
    return [
        *_draw_glyph(find, "mxgraph.kubernetes.frame", style, 0, 0, w, h),
        *_draw_glyph(find, "mxgraph.kubernetes.frame", style, w * 0.03, h * 0.03, w * 0.94, h * 0.94, SHAPE_FILL),
    ]


def _kubernetes_icon(find: FindStencil, style: Mapping[str, str], w: float, h: float) -> List[VectorPart]:
    glyph = _draw_glyph(find, icon_name("mxgraph.kubernetes.icon", style), style, w * 0.2, h * 0.2, w * 0.6, h * 0.6)
    return [*_kubernetes_frame(find, style, w, h), *glyph]


def _kubernetes_icon2(find: FindStencil, style: Mapping[str, str], w: float, h: float) -> List[VectorPart]:
    left, top, width, height = _KUBERNETES_GLYPHS.get(style.get("prIcon", ""), _KUBERNETES_GLYPH)
    size_w = size_h = min(w, h)
    if style.get("kubernetesLabel") == "1":  # Leave room for the caption
        size_w, size_h = size_w * 0.8, size_h * 0.72
    glyph = _draw_glyph(
        find, icon_name("mxgraph.kubernetes.icon2", style), style,
        w / 2 + left * size_w, top * h, width * size_w, height * size_h,
    )
    return [*_kubernetes_frame(find, style, w, h), *glyph]


def icon_name(shape_type: str, style: Mapping[str, str]) -> Optional[str]:
    """The stencil that a composed shape shows on its background."""
    icon = next((style[key] for key in ("resIcon", "prIcon", "grIcon") if style.get(key)), None)
    library = {"mxgraph.kubernetes.icon": "mxgraph.kubernetes", "mxgraph.kubernetes.icon2": "mxgraph.kubernetes2"}
    return f"{library[shape_type]}.{icon}" if icon and shape_type in library else icon


# Shapes that draw.io composes from a background and another stencil.
COMPOSITES: Dict[str, Callable[[FindStencil, Mapping[str, str], float, float], List[VectorPart]]] = {
    "mxgraph.aws4.resourceicon": _resource_icon,
    "mxgraph.aws4.producticon": _product_icon,
    "mxgraph.aws4.group": _group,
    "mxgraph.aws4.groupcenter": _group_center,
    "mxgraph.aws4.group2": _group2,
    "mxgraph.kubernetes.icon": _kubernetes_icon,
    "mxgraph.kubernetes.icon2": _kubernetes_icon2,
}
