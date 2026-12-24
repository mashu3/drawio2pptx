"""
Shapes that draw.io draws in code, for which PowerPoint has no shape that looks the same.

They are described like a stencil, so direction, colors and line width work as for stencils.
"""
import re
from typing import Mapping, Optional

from lxml import etree as ET

_TRIANGLE = """<shape w="100" h="100" strokewidth="inherit"><background><path>
    <move x="0" y="0"/><line x="100" y="50"/><line x="0" y="100"/><close/>
</path></background><foreground><fillstroke/></foreground></shape>"""

_ACTOR = """<shape w="30" h="50" strokewidth="inherit"><background><path>
    <move x="0" y="50"/>
    <curve x1="0" y1="30" x2="0" y2="20" x3="15" y3="20"/><curve x1="5" y1="20" x2="5" y2="0" x3="15" y3="0"/>
    <curve x1="25" y1="0" x2="25" y2="20" x3="15" y3="20"/><curve x1="30" y1="20" x2="30" y2="30" x3="30" y3="50"/>
    <close/>
</path></background><foreground><fillstroke/></foreground></shape>"""

_UML_ACTOR = """<shape w="12" h="12" strokewidth="inherit"><background>
    <ellipse x="3" y="0" w="6" h="3"/><fillstroke/>
    <path>
        <move x="6" y="3"/><line x="6" y="8"/><move x="0" y="4"/><line x="12" y="4"/>
        <move x="0" y="12"/><line x="6" y="8"/><line x="12" y="12"/>
    </path><stroke/>
</background></shape>"""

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

# A box with a line from its bottom to the end of the shape
_UML_LIFELINE = """<shape w="{w}" h="{h}" strokewidth="inherit"><background>
    <{box} x="0" y="0" w="{w}" h="{size}"/><fillstroke/>{line}
</background></shape>"""

_SHAPES = {"triangle": _TRIANGLE, "actor": _ACTOR, "umlactor": _UML_ACTOR, "note": _NOTE}


def _number(style: Mapping[str, str], key: str, default: float, most: float) -> float:
    try:
        value = float(style.get(key, default))
    except ValueError:
        value = default
    return max(0.0, min(most, value))


def _uml_frame(style: Mapping[str, str], w: float, h: float) -> str:
    tag_w, tag_h = _number(style, "width", 60, w), _number(style, "height", 30, h)
    color = style.get("swimlaneFillColor", "")
    body = ""
    if re.fullmatch("#[0-9A-Fa-f]{6}", color):
        body = f'<save/><fillcolor color="{color}"/><rect x="0" y="0" w="{w}" h="{h}"/><fill/><restore/>'
    return _UML_FRAME.format(
        w=w, h=h, tag_w=tag_w, tag_h=tag_h, notch_x=max(tag_w - 10, 0), notch_y=max(tag_h - 15, 0), body=body
    )


def _uml_lifeline(style: Mapping[str, str], w: float, h: float) -> str:
    size = _number(style, "size", 40, h)
    line = ""
    if size < h:
        dashed = "0" if style.get("lifelineDashed") == "0" else "1"
        line = f'<dashed dashed="{dashed}"/><path><move x="{w / 2}" y="{size}"/><line x="{w / 2}" y="{h}"/></path><stroke/>'
    return _UML_LIFELINE.format(w=w, h=h, size=size, line=line, box="roundrect" if style.get("rounded") == "1" else "rect")


def basic_shape(name: str, style: Mapping[str, str], w: float, h: float) -> Optional[ET._Element]:
    """Return the drawing of a shape in stencil format, or None if the name is unknown."""
    if style.get("direction") in ("north", "south"):
        w, h = h, w
    if name == "umlframe":
        return ET.fromstring(_uml_frame(style, w, h))
    if name == "umllifeline":
        return ET.fromstring(_uml_lifeline(style, w, h))
    source = _SHAPES.get(name)
    if source is None:
        return None
    size = _number(style, "size", 30, min(w, h))
    return ET.fromstring(source.format(w=w, h=h, s=size, x=w - size))
