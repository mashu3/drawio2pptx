"""
Helpers for the parts of DrawingML that python-pptx has no functions for.
"""
import math
from typing import Optional

from lxml import etree as ET

from ..data.lines import FILL_PATTERNS, map_dash_pattern
from ..geom.units import px_to_emu, px_to_pt
from ..model.intermediate import Gradient, Shadow, Style

_NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
_NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main"
_NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

_GRADIENT_ANGLES = {"east": 0, "south": 90, "west": 180, "north": 270}

RELATION_ID = f"{{{_NS_R}}}id"


def a(tag: str) -> str:
    """Name of a DrawingML element."""
    return f"{{{_NS_A}}}{tag}"


def p(tag: str) -> str:
    """Name of a PresentationML element."""
    return f"{{{_NS_P}}}{tag}"


def add_color(parent: ET._Element, color: str, opacity: float = 1.0) -> None:
    element = ET.SubElement(parent, a("srgbClr"), val=color)
    if opacity < 1:
        ET.SubElement(element, a("alpha"), val=str(round(max(opacity, 0) * 100000)))


def add_fill(parent: ET._Element, color: Optional[str], opacity: float = 1.0) -> None:
    """Add a fill of one color, or an explicit "no fill" for None."""
    if color is None:
        ET.SubElement(parent, a("noFill"))
    else:
        add_color(ET.SubElement(parent, a("solidFill")), color, opacity)


def add_shape_fill(parent: ET._Element, style: Style, opacity: float = 1.0) -> None:
    """Add the fill of a shape: a plain color, a gradient or a hatching."""
    opacity *= style.fill_opacity
    if style.fill and style.gradient_color:
        _add_gradient(parent, style, opacity)
    elif style.fill and style.fill_pattern:
        pattern = ET.SubElement(parent, a("pattFill"), prst=FILL_PATTERNS.get(style.fill_pattern, "wdUpDiag"))
        add_color(ET.SubElement(pattern, a("fgClr")), style.fill, opacity)
        add_color(ET.SubElement(pattern, a("bgClr")), "FFFFFF", opacity)
    else:
        add_fill(parent, style.fill, opacity)


def add_glass_fill(parent: ET._Element, end: float, opacity: float) -> None:
    """Add a white that fades out downwards. "end" is where it ends, as a part of the height."""
    gradient = ET.SubElement(parent, a("gradFill"), rotWithShape="1")
    stops = ET.SubElement(gradient, a("gsLst"))
    for position, alpha in ((0, 0.9), (round(min(end, 1.0) * 100000), 0.1), (100000, 0.1)):
        add_color(ET.SubElement(stops, a("gs"), pos=str(position)), "FFFFFF", alpha * opacity)
    ET.SubElement(gradient, a("lin"), ang="5400000", scaled="0")


def add_part_gradient(parent: ET._Element, color: str, gradient: Gradient, opacity: float) -> None:
    """Add the gradient of a part, which covers only some of the height or width of the shape."""
    element = ET.SubElement(parent, a("gradFill"), rotWithShape="1")
    stops = ET.SubElement(element, a("gsLst"))
    ends = [(color, gradient.start_opacity), (gradient.color, gradient.end_opacity)]
    if gradient.direction in ("north", "west"):
        ends.reverse()
    for position, (stop_color, stop_opacity) in zip((gradient.start, gradient.end), ends):
        position = round(max(0.0, min(1.0, position)) * 100000)
        add_color(ET.SubElement(stops, a("gs"), pos=str(position)), stop_color, stop_opacity * opacity)
    angle = "0" if gradient.direction in ("east", "west") else "5400000"
    ET.SubElement(element, a("lin"), ang=angle, scaled="0")


def _add_gradient(parent: ET._Element, style: Style, opacity: float) -> None:
    gradient = ET.SubElement(parent, a("gradFill"), rotWithShape="1")
    stops = ET.SubElement(gradient, a("gsLst"))
    for position, color in (("0", style.fill), ("100000", style.gradient_color)):
        add_color(ET.SubElement(stops, a("gs"), pos=position), color, opacity)
    direction = (style.gradient_direction or "").lower()
    if direction == "radial":
        path = ET.SubElement(gradient, a("path"), path="circle")
        ET.SubElement(path, a("fillToRect"), l="50000", t="50000", r="50000", b="50000")
    else:
        ET.SubElement(gradient, a("lin"), ang=str(_GRADIENT_ANGLES.get(direction, 90) * 60000), scaled="0")


def set_line(shape, style: Style) -> ET._Element:
    """Set the line of a python-pptx shape or connector and return its element."""
    line = shape._element.spPr.get_or_add_ln()
    for child in list(line):
        line.remove(child)
    write_line(line, style)
    return line


_MAX_LINE_WIDTH = 20116800  # PowerPoint cannot open files with wider lines


def write_line(line: ET._Element, style: Style) -> None:
    """Fill in the empty element of a line."""
    if style.stroke is not None and style.stroke_width > 0:
        line.set("w", str(min(int(px_to_pt(style.stroke_width)), _MAX_LINE_WIDTH)))
    add_fill(line, style.stroke, style.stroke_opacity)
    if style.stroke is not None:
        add_line_details(line, style, map_dash_pattern(style.dash))


def add_line_details(line: ET._Element, style: Style, dash: Optional[str]) -> None:
    """Add the dashes, ends and corners of a line. Without a pattern of its own, it gets the given dashes."""
    if style.line_cap:
        line.set("cap", {"round": "rnd", "square": "sq"}[style.line_cap])
    if dash and dash != "solid":
        if style.dash_pattern:
            dashes = ET.SubElement(line, a("custDash"))
            for length, gap in zip(style.dash_pattern[::2], style.dash_pattern[1::2]):
                ET.SubElement(dashes, a("ds"), d=str(int(length * 100000)), sp=str(int(gap * 100000)))
        else:
            ET.SubElement(line, a("prstDash"), val=dash)
    if style.line_join:
        ET.SubElement(line, a(style.line_join), **({"lim": "800000"} if style.line_join == "miter" else {}))


def add_shadow(effects: ET._Element, shadow: Shadow) -> None:
    """Add a shadow to a list of effects."""
    effect = ET.SubElement(
        effects, a("outerShdw"),
        blurRad=str(int(px_to_emu(shadow.blur))), dist=str(int(px_to_emu(math.hypot(shadow.dx, shadow.dy)))),
        dir=str(round(math.degrees(math.atan2(shadow.dy, shadow.dx)) * 60000) % (360 * 60000)),
        algn="ctr", rotWithShape="0",
    )
    add_color(effect, shadow.color, shadow.opacity)


def set_shadow(shape, shadow: Optional[Shadow]) -> None:
    """Set the shadow of a python-pptx shape or connector. Without one, it does not get the one of the theme."""
    shape.shadow.inherit = False
    if shadow is not None:
        add_shadow(shape._element.spPr.find(a("effectLst")), shadow)
