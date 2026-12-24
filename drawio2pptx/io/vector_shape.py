"""
Writes vector parts as native PowerPoint freeform shapes (DrawingML custGeom).
"""
from typing import Optional

from lxml import etree as ET
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE

from ..geom.units import px_to_emu
from ..model.intermediate import Style, VectorPart
from ..stencil.drawing import SHAPE_FILL, SHAPE_STROKE

_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
_COMMAND_TAGS = {"M": "moveTo", "L": "lnTo", "C": "cubicBezTo"}
_GRADIENT_ANGLE = {"east": 0, "south": 90, "west": 180, "north": 270}


def _a(tag: str) -> str:
    return f"{{{_NS}}}{tag}"


def _style_color(value: object, default: str) -> str:
    return str(value) if isinstance(value, RGBColor) else default


def _fill_color(color: Optional[str], style: Style) -> Optional[str]:
    if color == SHAPE_FILL:
        return _style_color(style.fill, "FFFFFF") if style.fill else None
    if color == SHAPE_STROKE:
        return None if style.no_stroke else _style_color(style.stroke, "000000")
    return color


def _add_color(parent: ET._Element, color: str, alpha: float = 1.0) -> None:
    element = ET.SubElement(parent, _a("srgbClr"), val=color)
    if alpha < 1:
        ET.SubElement(element, _a("alpha"), val=str(round(max(alpha, 0) * 100000)))


def _add_fill(parent: ET._Element, color: Optional[str], alpha: float = 1.0) -> None:
    if color is None:
        ET.SubElement(parent, _a("noFill"))
    else:
        _add_color(ET.SubElement(parent, _a("solidFill")), color, alpha)


def _add_gradient(parent: ET._Element, start: str, end: str, direction: Optional[str], alpha: float) -> None:
    gradient = ET.SubElement(parent, _a("gradFill"), rotWithShape="1")
    stops = ET.SubElement(gradient, _a("gsLst"))
    for position, color in (("0", start), ("100000", end)):
        _add_color(ET.SubElement(stops, _a("gs"), pos=position), color, alpha)
    angle = _GRADIENT_ANGLE.get((direction or "").lower(), 90)
    ET.SubElement(gradient, _a("lin"), ang=str(angle * 60000), scaled="0")


def _add_geometry(parent: ET._Element, part: VectorPart, w: float, h: float) -> None:
    geometry = ET.SubElement(parent, _a("custGeom"))
    for tag in ("avLst", "gdLst", "ahLst", "cxnLst"):
        ET.SubElement(geometry, _a(tag))
    # Same order as the connection sites of a rectangle: top, left, bottom, right
    for angle, x, y in (("3cd4", "hc", "t"), ("cd2", "l", "vc"), ("cd4", "hc", "b"), ("0", "r", "vc")):
        ET.SubElement(ET.SubElement(geometry.find(_a("cxnLst")), _a("cxn"), ang=angle), _a("pos"), x=x, y=y)
    ET.SubElement(geometry, _a("rect"), l="0", t="0", r="r", b="b")
    # Use the shape size in EMU as path units: some viewers do not scale path coordinates.
    path_list = ET.SubElement(geometry, _a("pathLst"))
    size = {"w": str(int(px_to_emu(w))), "h": str(int(px_to_emu(h)))}
    path = ET.SubElement(path_list, _a("path"), **size)
    for op, *values in part.commands:
        if op == "Z":
            ET.SubElement(path, _a("close"))
            continue
        command = ET.SubElement(path, _a(_COMMAND_TAGS[op]))
        for x, y in zip(values[::2], values[1::2]):
            ET.SubElement(command, _a("pt"), x=str(int(px_to_emu(x))), y=str(int(px_to_emu(y))))


def add_vector_part(shapes, part: VectorPart, style: Style, x: float, y: float, w: float, h: float):
    """
    Add one part to ``shapes`` (a slide's or group's shape collection).

    Every part spans the full bounds of the draw.io shape, so rotating or flipping the
    parts individually keeps them aligned.
    """
    shp = shapes.add_shape(MSO_SHAPE.RECTANGLE, px_to_emu(x), px_to_emu(y), px_to_emu(w), px_to_emu(h))
    properties = shp._element.spPr
    for child in list(properties):
        if child.tag != _a("xfrm"):
            properties.remove(child)
    _add_geometry(properties, part, w, h)

    fill = _fill_color(part.fill, style)
    if fill and part.fill == SHAPE_FILL and style.gradient_color:
        _add_gradient(
            properties, fill, _style_color(style.gradient_color, "E0E0E0"),
            style.gradient_direction, part.fill_alpha,
        )
    else:
        _add_fill(properties, fill, part.fill_alpha)

    line = ET.SubElement(properties, _a("ln"), w=str(int(px_to_emu(part.stroke_width))))
    _add_fill(line, _fill_color(part.stroke, style), part.stroke_alpha)
    if part.dashed:
        ET.SubElement(line, _a("prstDash"), val="dash")
    return shp
