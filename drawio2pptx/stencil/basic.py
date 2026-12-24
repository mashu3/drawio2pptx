"""
Shapes that draw.io draws in code, for which PowerPoint has no shape that looks the same.

They are described like a stencil, so direction, colors and line width work as for stencils.
"""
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

_SHAPES = {"triangle": _TRIANGLE, "actor": _ACTOR, "umlactor": _UML_ACTOR, "note": _NOTE}


def basic_shape(name: str, style: Mapping[str, str], w: float, h: float) -> Optional[ET._Element]:
    """Return the drawing of a shape in stencil format, or None if the name is unknown."""
    source = _SHAPES.get(name)
    if source is None:
        return None
    if style.get("direction") in ("north", "south"):
        w, h = h, w
    try:
        size = float(style.get("size", 30))
    except ValueError:
        size = 30.0
    size = max(0.0, min(w, h, size))
    return ET.fromstring(source.format(w=w, h=h, s=size, x=w - size))
