"""
Converts draw.io stencils into vector parts (px coordinates relative to the shape).

Follows the drawing rules of draw.io's mxStencil.js. The AWS and Kubernetes
shapes that draw.io composes in code are handled by ``COMPOSITES``.
"""
from dataclasses import replace
from typing import Callable, Dict, List, Mapping, Optional, Tuple

from lxml import etree as ET

from ..data.shapes import style_number
from ..model.intermediate import SHAPE_FILL, SHAPE_STROKE, Gradient, Label, VectorPart
from .canvas import Canvas, hex_color, merge, rect_commands

FindStencil = Callable[[Optional[str]], Optional[ET._Element]]
Icons = Mapping[str, ET._Element]  # Stencils that are part of another one
Bounds = Tuple[float, float, float, float]  # x, y, width and height


def _number(element: ET._Element, name: str, default: float = 0.0) -> float:
    try:
        return float(element.get(name))
    except (TypeError, ValueError):
        return default


_SHAPE_COLORS = {"fill": SHAPE_FILL, "fillColor": SHAPE_FILL, "stroke": SHAPE_STROKE, "strokeColor": SHAPE_STROKE}


def _resolve_color(element: ET._Element, style: Mapping[str, str]) -> Optional[str]:
    value = (element.get("color") or "").strip()
    if value in _SHAPE_COLORS:
        return _SHAPE_COLORS[value]
    if value.lower() == "none":
        return None
    if hex_color(value):
        return hex_color(value)
    # Any other value names a style key, with an optional default color.
    fallback = "#ffffff" if element.tag == "fillcolor" else "#000000"
    styled = style.get(value) or element.get("default")
    if styled == "default":
        styled = element.get("default") or fallback
    if styled is None or styled.lower() == "none":
        return None
    if styled in _SHAPE_COLORS:
        return _SHAPE_COLORS[styled]
    return hex_color(styled) or hex_color(fallback)


class _StencilPainter(Canvas):
    """Runs the drawing instructions of one stencil."""

    def __init__(
        self, stencil: ET._Element, style: Mapping[str, str],
        x: float, y: float, w: float, h: float,
        fill: Optional[str], stroke: Optional[str], icons: Icons,
    ):
        super().__init__(style, x, y, w, h)
        self.icons = icons
        w0, h0 = _number(stencil, "w", 100) or 100, _number(stencil, "h", 100) or 100
        self.sx, self.sy = self.w / w0, self.h / h0
        if stencil.get("aspect") == "fixed":
            self.sx = self.sy = min(self.sx, self.sy)
            self.x += (self.w - w0 * self.sx) / 2
            self.y += (self.h - h0 * self.sy) / 2
        self.scale = min(self.sx, self.sy)
        self.state.fill, self.state.stroke = fill, stroke
        if stencil.get("strokewidth") != "inherit":
            self.state.stroke_width = _number(stencil, "strokewidth", 1) * self.scale

    def point(self, element: ET._Element, suffix: str = "") -> Tuple[float, float]:
        return (
            self.x + _number(element, "x" + suffix) * self.sx,
            self.y + _number(element, "y" + suffix) * self.sy,
        )

    def draw(self, section: Optional[ET._Element]) -> None:
        for element in section if section is not None else ():
            handler = getattr(self, "_do_" + str(element.tag).replace("-", "_"), None)
            if handler:
                handler(element)

    def _do_path(self, element: ET._Element) -> None:
        self.begin()
        self.draw(element)

    def _do_move(self, element: ET._Element) -> None:
        self.move(*self.point(element))

    def _do_line(self, element: ET._Element) -> None:
        self.line(*self.point(element))

    def _do_curve(self, element: ET._Element) -> None:
        self.curve(*self.point(element, "1"), *self.point(element, "2"), *self.point(element, "3"))

    def _do_quad(self, element: ET._Element) -> None:
        self.quad(*self.point(element, "1"), *self.point(element, "2"))

    def _do_arc(self, element: ET._Element) -> None:
        self.arc(
            _number(element, "rx") * self.sx, _number(element, "ry") * self.sy, _number(element, "x-axis-rotation"),
            _number(element, "large-arc-flag") != 0, _number(element, "sweep-flag") != 0, *self.point(element),
        )

    def _do_close(self, _: ET._Element) -> None:
        self.close()

    def _bounds(self, element: ET._Element) -> Bounds:
        return (*self.point(element), _number(element, "w") * self.sx, _number(element, "h") * self.sy)

    def _do_rect(self, element: ET._Element) -> None:
        self.rect(*self._bounds(element))

    def _do_roundrect(self, element: ET._Element) -> None:
        x, y, w, h = self._bounds(element)
        radius = min(w, h) * (_number(element, "arcsize") or 15) / 100
        radius = min(radius, w / 2, h / 2)
        self.round_rect(x, y, w, h, radius, radius)

    def _do_ellipse(self, element: ET._Element) -> None:
        self.ellipse(*self._bounds(element))

    def _do_text(self, element: ET._Element) -> None:
        rotation = -_number(element, "rotation") - (90 if element.get("vertical") == "1" else 0)
        if element.get("align-shape") == "0":  # The text stays level if the shape is rotated
            rotation -= style_number(self.style, "rotation", 0.0)
        self.text(
            element.get("str") or "", *self.point(element), element.get("align") or "left",
            element.get("valign") or "top", rotation,
        )

    def _do_fontsize(self, element: ET._Element) -> None:
        self.state.font_size = _number(element, "size", 11) * self.scale

    def _do_fontstyle(self, element: ET._Element) -> None:
        self.state.font_style = int(_number(element, "style"))

    def _do_fontfamily(self, element: ET._Element) -> None:
        self.state.font_family = element.get("family")

    def _do_fontcolor(self, element: ET._Element) -> None:
        self.state.font_color = _resolve_color(element, self.style)

    def _do_include_shape(self, element: ET._Element) -> None:
        """Draw another stencil with the current colors."""
        stencil = self.icons.get(element.get("name") or "")
        if stencil is None:
            return
        width = _number(element, "strokewidth", 1) if element.get("strokewidth") else None
        bounds = self._bounds(element)
        include_stencil(self, stencil, swap_sides(bounds) if self.is_sideways else bounds, self.icons, width)

    def _do_fill(self, _: ET._Element) -> None:
        self.paint(True, False)

    def _do_stroke(self, _: ET._Element) -> None:
        self.paint(False, True)

    def _do_fillstroke(self, _: ET._Element) -> None:
        self.paint(True, True)

    def _do_save(self, _: ET._Element) -> None:
        self.save()

    def _do_restore(self, _: ET._Element) -> None:
        self.restore()

    def _do_fillcolor(self, element: ET._Element) -> None:
        self.state.fill = _resolve_color(element, self.style)
        self.state.gradient = None

    def _do_gradient(self, element: ET._Element) -> None:
        """Change the fill color towards another one. Only the shapes of this package have this."""
        color, alpha = _resolve_color(element, self.style), _number(element, "alpha", 1)
        if color:
            self.state.gradient = Gradient(
                color, element.get("direction") or "south", start_opacity=alpha, end_opacity=alpha
            )

    def _do_strokecolor(self, element: ET._Element) -> None:
        self.state.stroke = _resolve_color(element, self.style)

    def _do_strokewidth(self, element: ET._Element) -> None:
        scale = 1 if element.get("fixed") == "1" else self.scale
        self.state.stroke_width = _number(element, "width", 1) * scale

    def _do_dashed(self, element: ET._Element) -> None:
        self.state.dashed = _number(element, "dashed") == 1

    def _do_alpha(self, element: ET._Element) -> None:
        self.set_alpha(_number(element, "alpha", 1))

    def _do_fillalpha(self, element: ET._Element) -> None:
        self.state.fill_alpha = _number(element, "alpha", 1)

    def _do_strokealpha(self, element: ET._Element) -> None:
        self.state.stroke_alpha = _number(element, "alpha", 1)


def swap_sides(bounds: Bounds) -> Bounds:
    """
    The same place with the other proportions.

    draw.io lays out a stencil that is part of a shape for the direction of the shape, although this is turned already.
    """
    x, y, w, h = bounds
    return (x + (w - h) / 2, y + (h - w) / 2, h, w)


def include_stencil(
    canvas: Canvas, stencil: ET._Element, bounds: Bounds, icons: Icons,
    stroke_width: Optional[float] = None, direction: str = "",
) -> None:
    """Draw a stencil as a part of something else, with the current colors."""
    style = {**canvas.style, "direction": direction}
    painter = _StencilPainter(stencil, style, *bounds, None, None, icons)
    painter.is_sideways = canvas.is_sideways
    own_width = painter.state.stroke_width
    painter.state = replace(canvas.state, gradient=None)
    if stencil.get("strokewidth") != "inherit":
        painter.state.stroke_width = own_width
    painter.draw(stencil.find("background"))
    painter.draw(stencil.find("foreground"))
    canvas.include(painter, stroke_width)


def draw_stencil(
    stencil: ET._Element, style: Mapping[str, str],
    x: float, y: float, w: float, h: float,
    fill: Optional[str] = SHAPE_FILL, stroke: Optional[str] = SHAPE_STROKE, icons: Optional[Icons] = None,
) -> List[VectorPart]:
    """Draw a stencil into the given bounds, without its texts."""
    return draw_with_texts(stencil, style, x, y, w, h, fill, stroke, icons)[0]


def draw_with_texts(
    stencil: ET._Element, style: Mapping[str, str],
    x: float, y: float, w: float, h: float,
    fill: Optional[str] = SHAPE_FILL, stroke: Optional[str] = SHAPE_STROKE, icons: Optional[Icons] = None,
) -> Tuple[List[VectorPart], List[Label]]:
    """Draw a stencil into the given bounds. Returns its parts and its texts."""
    painter = _StencilPainter(stencil, style, x, y, w, h, fill, stroke, icons or {})
    painter.draw(stencil.find("background"))
    painter.draw(stencil.find("foreground"))
    return merge(painter.parts, x, y, w, h), painter.texts


def _draw_glyph(
    find: FindStencil, name: Optional[str], style: Mapping[str, str],
    x: float, y: float, size_w: float, size_h: float, color: Optional[str] = SHAPE_STROKE,
) -> List[VectorPart]:
    stencil = find(name)
    if stencil is None:
        return []
    bounds = (x, y, size_w, size_h)
    if style.get("direction") in ("north", "south"):
        bounds = swap_sides(bounds)
    return draw_stencil(stencil, {**style, "direction": ""}, *bounds, fill=color, stroke=None)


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


# Shapes that draw.io composes from a background and another stencil. Their direction does not turn them yet.
COMPOSITES: Dict[str, Callable[[FindStencil, Mapping[str, str], float, float], List[VectorPart]]] = {
    "mxgraph.aws4.resourceicon": _resource_icon,
    "mxgraph.aws4.producticon": _product_icon,
    "mxgraph.aws4.group": _group,
    "mxgraph.aws4.groupcenter": _group_center,
    "mxgraph.aws4.group2": _group2,
    "mxgraph.kubernetes.icon": _kubernetes_icon,
    "mxgraph.kubernetes.icon2": _kubernetes_icon2,
}
