"""
Events and gateways of BPMN, which draw.io draws in code.

A shape has up to three layers: the diamond of a gateway, the rings of an event and a symbol.
"""
import math
from typing import Dict, List, Mapping, Sequence, Tuple

from ..data.shapes import style_number

BPMN_SHAPES = ("mxgraph.bpmn.shape", "mxgraph.bpmn.event", "mxgraph.bpmn.gateway2")

_Points = Sequence[Tuple[float, float]]


def _plus(center: float, reach: float, half: float) -> List[Tuple[float, float]]:
    low, high, start, end = center - half, center + half, center - reach, center + reach
    return [
        (low, start), (high, start), (high, low), (end, low), (end, high), (high, high),
        (high, end), (low, end), (low, high), (start, high), (start, low), (low, low),
    ]


def _cross(reach_x: float, reach_y: float, half: float) -> List[Tuple[float, float]]:
    """A plus turned by 45 degrees. Its arms end at the corners of a box."""
    turned = [((x - y) * math.sqrt(0.5), (x + y) * math.sqrt(0.5)) for x, y in _plus(0, 1, half)]
    size = max(x for x, _ in turned)
    return [(50 + x / size * reach_x, 50 + y / size * reach_y) for x, y in turned]


def _star() -> List[Tuple[float, float]]:
    radii = (100 / 3, 100 / 3 / math.sqrt(3))
    return [
        (50 + radii[i % 2] * math.sin(i * math.pi / 6), 50 - radii[i % 2] * math.cos(i * math.pi / 6)) for i in range(12)
    ]


# Outlines of the symbols, in percent of the event or gateway
_OUTLINES: Dict[str, List[_Points]] = {
    "message": [[(15, 30), (85, 30), (85, 70), (15, 70)]],
    "conditional": [[(30, 16), (70, 16), (70, 84), (30, 84)]],
    "escalation": [[(19, 72), (50, 15), (81, 72), (50, 44)]],
    "link": [[(27, 58), (27, 42), (56, 42), (56, 33), (73, 50), (56, 67), (56, 58)]],
    "error": [[(21, 75), (40, 30), (57, 56), (79, 24), (60, 72), (43, 50)]],
    "cancel": [_cross(28, 28, 0.15)],
    "compensation": [[(28, 50), (50, 35), (50, 65)], [(50, 50), (72, 35), (72, 65)]],
    "signal": [[(19, 72), (50, 15), (81, 72)]],
    "multiple": [[(20, 41), (50, 19), (80, 41), (69, 75), (31, 75)]],
    "parallelMultiple": [_plus(50, 30, 7)],
    "star": [_star()],
    "exclusiveGw": [_cross(38, 50, 0.13)],
    "parallelGw": [_plus(50, 50, 12)],
    "complexGw": [_plus(50, 50, 6), _cross(40, 40, 0.1)],
}
# Lines on top of them
_LINES: Dict[str, List[_Points]] = {
    "message": [[(15, 30), (50, 50), (85, 30)]],
    "conditional": [[(30, y), (62, y)] for y in (23, 41, 59, 77)],
    "timer": [
        [(50 + r * math.sin(i * math.pi / 6), 50 - r * math.cos(i * math.pi / 6)) for r in (34, 39)] for i in range(12)
    ] + [[(52, 17), (50, 50), (72, 51)]],
}
_NO_SYMBOL = ("general", "standard", "none")
_CIRCLES = {"timer": 39, "terminate": 45}  # Radius in percent
_SIGNS = ("exclusiveGw", "parallelGw", "complexGw")


def has_bpmn_symbol(name: str) -> bool:
    return name in _NO_SYMBOL or name in _OUTLINES or name in _CIRCLES


def _ellipse(x: float, y: float, w: float, h: float) -> str:
    return f'<ellipse x="{x}" y="{y}" w="{w}" h="{h}"/>' if w > 0 and h > 0 else "<path/>"


def _path(lines: Sequence[_Points], box: Sequence[float], close: bool) -> str:
    x, y, w, h = box
    path = ""
    for line in lines:
        for index, (px, py) in enumerate(line):
            path += f'<{"line" if index else "move"} x="{x + px * w / 100}" y="{y + py * h / 100}"/>'
        path += "<close/>" if close else ""
    return f"<path>{path}</path>"


def _draw_rings(kind: str, box: Sequence[float], stroke_width: float) -> str:
    """The one or two rings of an event."""
    x, y, w, h = box
    if kind == "end":
        return (
            f'<save/><strokewidth width="{3 * stroke_width}" fixed="1"/>{_ellipse(*box)}<fillstroke/><restore/>'
        )
    rings = _ellipse(*box) + "<fillstroke/>"
    if kind in ("catching", "boundInt", "boundNonint"):
        rings += _ellipse(x + 2, y + 2, w - 4, h - 4) + "<stroke/>"
    elif kind == "throwing":
        rings += _ellipse(x + 0.02 * w + 2, y + 0.02 * h + 2, 0.96 * w - 4, 0.96 * h - 4) + "<stroke/>"
    return f'<save/><dashed dashed="1"/>{rings}<restore/>' if kind in ("eventNonint", "boundNonint") else rings


def _draw_symbol(name: str, box: Sequence[float], solid: bool) -> str:
    """A symbol. Those of events that throw something are solid."""
    x, y, w, h = box
    colors = '<fillcolor color="stroke"/><strokecolor color="fill"/>' if solid or name in _SIGNS else ""
    if name == "star":
        colors = '<fillcolor color="stroke"/>'
    if name in _CIRCLES:
        radius = _CIRCLES[name] / 100
        outline = _ellipse(x + (0.5 - radius) * w, y + (0.5 - radius) * h, 2 * radius * w, 2 * radius * h)
        drawing = outline + "<fillstroke/>"
    else:
        paint = "<fill/>" if name in _SIGNS or (solid and name == "error") else "<fillstroke/>"
        drawing = "".join(_path([outline], box, close=True) + paint for outline in _OUTLINES[name])
    if name in _LINES:
        drawing += _path(_LINES[name], box, close=False) + "<stroke/>"
    return f"<save/>{colors}{drawing}<restore/>"


def draw_event(style: Mapping[str, str], box: Sequence[float]) -> str:
    """The rings and the symbol that the style asks for."""
    drawing = ""
    kind, symbol = style.get("outline", "none"), style.get("symbol", "general")
    if kind in ("standard", "eventInt", "eventNonint", "catching", "boundInt", "boundNonint", "throwing", "end"):
        drawing += _draw_rings(kind, box, style_number(style, "strokeWidth", 1.0))
    if symbol not in _NO_SYMBOL and has_bpmn_symbol(symbol):
        drawing += _draw_symbol(symbol, box, solid=kind in ("throwing", "end"))
    return drawing


def draw_bpmn_shape(name: str, style: Mapping[str, str], w: float, h: float) -> str:
    """Return the drawing of a shape in stencil format."""
    box = (0.0, 0.0, w, h)
    is_new = name == "mxgraph.bpmn.gateway2"
    if not is_new and (name == "mxgraph.bpmn.event" or style.get("background") != "gateway"):
        return draw_event(style, box)
    diamond = _path([[(50, 0), (100, 50), (50, 100), (0, 50)]], box, close=True) + "<fillstroke/>"
    middle = (w / 4, h / 4, w / 2, h / 2)
    if not is_new:
        return diamond + draw_event(style, middle)
    sign = style.get("gwType", "event") + "Gw"
    if sign in _SIGNS:
        return diamond + _draw_symbol(sign, middle, solid=False)
    if style.get("outline", "none") == "none":
        return diamond
    return diamond + draw_event(style, (0.2 * w, 0.2 * h, 0.6 * w, 0.6 * h))
