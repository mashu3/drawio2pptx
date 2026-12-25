"""
Writes vector parts as native PowerPoint freeform shapes (DrawingML custGeom).
"""
from typing import Optional

from lxml import etree as ET
from pptx.enum.shapes import MSO_SHAPE

from ..geom.units import px_to_emu
from ..model.intermediate import SHAPE_FILL, SHAPE_STROKE, Style, VectorPart
from .xml import a, add_color, add_fill

_COMMAND_TAGS = {"M": "moveTo", "L": "lnTo", "C": "cubicBezTo"}
_GRADIENT_ANGLE = {"east": 0, "south": 90, "west": 180, "north": 270}


def _resolve_color(color: Optional[str], style: Style) -> Optional[str]:
    return {SHAPE_FILL: style.fill, SHAPE_STROKE: style.stroke}.get(color, color)


def _add_gradient(parent: ET._Element, start: str, end: str, direction: Optional[str], alpha: float) -> None:
    gradient = ET.SubElement(parent, a("gradFill"), rotWithShape="1")
    stops = ET.SubElement(gradient, a("gsLst"))
    for position, color in (("0", start), ("100000", end)):
        add_color(ET.SubElement(stops, a("gs"), pos=position), color, alpha)
    angle = _GRADIENT_ANGLE.get((direction or "").lower(), 90)
    ET.SubElement(gradient, a("lin"), ang=str(angle * 60000), scaled="0")


def _add_geometry(parent: ET._Element, part: VectorPart, w: float, h: float) -> None:
    geometry = ET.SubElement(parent, a("custGeom"))
    for tag in ("avLst", "gdLst", "ahLst", "cxnLst"):
        ET.SubElement(geometry, a(tag))
    # Same order as the connection sites of a rectangle: top, left, bottom, right
    for angle, x, y in (("3cd4", "hc", "t"), ("cd2", "l", "vc"), ("cd4", "hc", "b"), ("0", "r", "vc")):
        ET.SubElement(ET.SubElement(geometry.find(a("cxnLst")), a("cxn"), ang=angle), a("pos"), x=x, y=y)
    ET.SubElement(geometry, a("rect"), l="0", t="0", r="r", b="b")
    # Use the shape size in EMU as path units: some viewers do not scale path coordinates.
    path_list = ET.SubElement(geometry, a("pathLst"))
    size = {"w": str(int(px_to_emu(w))), "h": str(int(px_to_emu(h)))}
    path = ET.SubElement(path_list, a("path"), **size)
    for op, *values in part.commands:
        if op == "Z":
            ET.SubElement(path, a("close"))
            continue
        command = ET.SubElement(path, a(_COMMAND_TAGS[op]))
        for x, y in zip(values[::2], values[1::2]):
            ET.SubElement(command, a("pt"), x=str(int(px_to_emu(x))), y=str(int(px_to_emu(y))))


def add_vector_part(shapes, part: VectorPart, style: Style, x: float, y: float, w: float, h: float):
    """
    Add one part to ``shapes`` (a slide's or group's shape collection).

    Every part spans the full bounds of the draw.io shape, so rotating or flipping the
    parts individually keeps them aligned.
    """
    shp = shapes.add_shape(MSO_SHAPE.RECTANGLE, px_to_emu(x), px_to_emu(y), px_to_emu(w), px_to_emu(h))
    properties = shp._element.spPr
    for child in list(properties):
        if child.tag != a("xfrm"):
            properties.remove(child)
    _add_geometry(properties, part, w, h)

    fill, fill_opacity = _resolve_color(part.fill, style), part.fill_alpha * style.fill_opacity
    if fill and part.fill == SHAPE_FILL and style.gradient_color:
        _add_gradient(properties, fill, style.gradient_color, style.gradient_direction, fill_opacity)
    else:
        add_fill(properties, fill, fill_opacity)

    line = ET.SubElement(properties, a("ln"), w=str(int(px_to_emu(part.stroke_width))))
    add_fill(line, _resolve_color(part.stroke, style), part.stroke_alpha * style.stroke_opacity)
    if part.dashed:
        ET.SubElement(line, a("prstDash"), val="dash")
    return shp
