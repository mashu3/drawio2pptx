"""
Shapes that draw.io draws in code, for which PowerPoint has no shape that looks the same.

They are described like a stencil, so direction, colors and line width work as for stencils.
"""
import re
from typing import Mapping, Optional, Sequence

from lxml import etree as ET

from ..data.shapes import shape_size
from .bpmn import draw_bpmn_shape

_TRIANGLE = """<shape w="100" h="100" strokewidth="inherit"><background><path>
    <move x="0" y="0"/><line x="100" y="50"/><line x="0" y="100"/><close/>
</path></background><foreground><fillstroke/></foreground></shape>"""

_ACTOR = """<shape w="30" h="50" strokewidth="inherit"><background><path>
    <move x="0" y="50"/>
    <curve x1="0" y1="30" x2="0" y2="20" x3="15" y3="20"/><curve x1="5" y1="20" x2="5" y2="0" x3="15" y3="0"/>
    <curve x1="25" y1="0" x2="25" y2="20" x3="15" y3="20"/><curve x1="30" y1="20" x2="30" y2="30" x3="30" y3="50"/>
    <close/>
</path></background><foreground><fillstroke/></foreground></shape>"""

# The folded corner keeps its size (px) when the shape is resized.
_NOTE = """<shape w="{w}" h="{h}" strokewidth="inherit"><background><path>
    <move x="0" y="0"/><line x="{x}" y="0"/><line x="{w}" y="{s}"/><line x="{w}" y="{h}"/><line x="0" y="{h}"/><close/>
</path><fillstroke/><path>
    <move x="{x}" y="0"/><line x="{x}" y="{s}"/><line x="{w}" y="{s}"/>
</path><stroke/></background></shape>"""

# Only the tag with the title is filled; the frame shows what is behind it.
_UML_FRAME = """<shape w="{w}" h="{h}" strokewidth="inherit"><background>{body}<path>
    <move x="0" y="0"/><line x="{tag_w}" y="0"/><line x="{tag_w}" y="{notch_y}"/>
    <line x="{notch_x}" y="{tag_h}"/><line x="0" y="{tag_h}"/><close/>
</path><fillstroke/><path>
    <move x="{tag_w}" y="0"/><line x="{w}" y="0"/><line x="{w}" y="{h}"/><line x="0" y="{h}"/><line x="0" y="{tag_h}"/>
</path><stroke/></background></shape>"""

# A tab on top of a box
_FOLDER = """<shape w="{w}" h="{h}" strokewidth="inherit"><background><path>
    <move x="{left}" y="{tab_h}"/><line x="{left}" y="0"/><line x="{right}" y="0"/><line x="{right}" y="{tab_h}"/>
    <move x="0" y="{tab_h}"/><line x="{w}" y="{tab_h}"/><line x="{w}" y="{h}"/><line x="0" y="{h}"/><close/>
</path><fillstroke/></background></shape>"""

_SHAPES = {"triangle": _TRIANGLE, "actor": _ACTOR, "note": _NOTE}


def _size(shape_type: str, style: Mapping[str, str], key: str, most: float) -> float:
    return max(0.0, min(most, shape_size(shape_type, style, key)))


def _uml_frame(style: Mapping[str, str], w: float, h: float) -> str:
    tag_w, tag_h = _size("umlframe", style, "width", w), _size("umlframe", style, "height", h)
    color = style.get("swimlaneFillColor", "")
    body = ""
    if re.fullmatch("#[0-9A-Fa-f]{6}", color):
        body = f'<save/><fillcolor color="{color}"/><rect x="0" y="0" w="{w}" h="{h}"/><fill/><restore/>'
    return _UML_FRAME.format(
        w=w, h=h, tag_w=tag_w, tag_h=tag_h, notch_x=max(tag_w - 10, 0), notch_y=max(tag_h - 15, 0), body=body
    )


def _folder(style: Mapping[str, str], w: float, h: float) -> str:
    tab_w, tab_h = _size("folder", style, "tabWidth", w), _size("folder", style, "tabHeight", h)
    left = 0.0 if style.get("tabPosition") == "left" else w - tab_w
    return _FOLDER.format(w=w, h=h, tab_h=tab_h, left=left, right=left + tab_w)


def _ellipse(x: float, y: float, w: float, h: float) -> str:
    return f'<ellipse x="{x}" y="{y}" w="{w}" h="{h}"/>'


def _lines(*lines: Sequence[float]) -> str:
    """Separate lines, each given as x1, y1, x2, y2."""
    path = "".join(f'<move x="{x1}" y="{y1}"/><line x="{x2}" y="{y2}"/>' for x1, y1, x2, y2 in lines)
    return f"<path>{path}</path><stroke/>"


def _state(w: float, h: float) -> str:
    """The dot of a start or end state, 4 px smaller than the shape on every side."""
    inset = min(4.0, w / 2, h / 2)
    return _ellipse(inset, inset, w - 2 * inset, h - 2 * inset) + "<fillstroke/>"


# Symbols that may also stand at the top of a lifeline
_SYMBOLS = {
    "umlactor": lambda w, h: _ellipse(w / 4, 0, w / 2, h / 4) + "<fillstroke/>" + _lines(
        (w / 2, h / 4, w / 2, h * 2 / 3), (0, h / 3, w, h / 3), (0, h, w / 2, h * 2 / 3), (w / 2, h * 2 / 3, w, h)
    ),
    "umlboundary": lambda w, h: (
        _lines((0, h / 4, 0, h * 3 / 4), (0, h / 2, w / 6, h / 2)) + _ellipse(w / 6, 0, w * 5 / 6, h) + "<fillstroke/>"
    ),
    "umlentity": lambda w, h: _ellipse(0, 0, w, h) + "<fillstroke/>" + _lines((w / 8, h, w * 7 / 8, h)),
    "umlcontrol": lambda w, h: (
        _lines((w * 3 / 8, h * 0.1375, w * 5 / 8, 0)) + _ellipse(0, h / 8, w, h * 7 / 8) + "<fillstroke/>"
        + _lines((w * 3 / 8, h * 0.1375, w * 5 / 8, h / 4))
    ),
}
_DRAWN = {
    **_SYMBOLS,
    "startstate": _state,
    "endstate": lambda w, h: _state(w, h) + _ellipse(0, 0, w, h) + "<stroke/>",
}


def has_symbol(name: str) -> bool:
    """Whether a lifeline can start with this symbol."""
    return name.lower() in _SYMBOLS


def _uml_lifeline(style: Mapping[str, str], w: float, h: float) -> str:
    """A box or symbol with a line from its bottom to the end of the shape."""
    size = _size("umllifeline", style, "size", h)
    symbol = _SYMBOLS.get(style.get("participant", "").lower())
    box = "roundrect" if style.get("rounded") == "1" else "rect"
    head = symbol(w, size) if symbol else f'<{box} x="0" y="0" w="{w}" h="{size}"/><fillstroke/>'
    if size >= h:
        return head
    dashed = "0" if style.get("lifelineDashed") == "0" else "1"
    return f'{head}<dashed dashed="{dashed}"/>' + _lines((w / 2, size, w / 2, h))


def _shape(w: float, h: float, drawing: str) -> ET._Element:
    return ET.fromstring(f'<shape w="{w}" h="{h}" strokewidth="inherit"><background>{drawing}</background></shape>')


def basic_shape(name: str, style: Mapping[str, str], w: float, h: float) -> Optional[ET._Element]:
    """Return the drawing of a shape in stencil format, or None if the name is unknown."""
    if style.get("direction") in ("north", "south"):
        w, h = h, w
    if name == "umlframe":
        return ET.fromstring(_uml_frame(style, w, h))
    if name == "folder":
        return ET.fromstring(_folder(style, w, h))
    if name == "umllifeline":
        return _shape(w, h, _uml_lifeline(style, w, h))
    if name == "mxgraph.bpmn.shape":
        return _shape(w, h, draw_bpmn_shape(style, w, h))
    if name in _DRAWN:
        return _shape(w, h, _DRAWN[name](w, h))
    source = _SHAPES.get(name)
    if source is None:
        return None
    size = _size("note", style, "size", min(w, h))
    return ET.fromstring(source.format(w=w, h=h, s=size, x=w - size))
