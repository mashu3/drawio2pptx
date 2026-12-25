"""
Helpers for the parts of DrawingML that python-pptx has no functions for.
"""
from typing import Optional

from lxml import etree as ET

from ..geom.units import px_to_pt

_NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
_NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main"
_NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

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


def set_line(shape, color: Optional[str], width: float, opacity: float = 1.0, dash: Optional[str] = None) -> ET._Element:
    """Set the line (width in px) of a python-pptx shape or connector and return its element."""
    line = shape._element.spPr.get_or_add_ln()
    for child in list(line):
        line.remove(child)
    if color is not None and width > 0:
        line.set("w", str(int(px_to_pt(width))))
    add_fill(line, color, opacity)
    if color is not None and dash and dash != "solid":
        ET.SubElement(line, a("prstDash"), val=dash)
    return line
