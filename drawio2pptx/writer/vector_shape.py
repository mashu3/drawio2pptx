"""
Writes vector parts as native PowerPoint freeform shapes (DrawingML custGeom).
"""
from typing import Dict, List, Optional, Sequence, Tuple

from lxml import etree as ET
from pptx.enum.shapes import MSO_SHAPE

from ..geom.units import px_to_emu
from ..model.intermediate import GLASS_FILL, SHAPE_FILL, SHAPE_STROKE, Gradient, ShapeElement, Style, VectorPart
from ..stencil.winding import flatten
from .xml import a, add_fill, add_glass_fill, add_line_details, add_part_gradient, add_shape_fill

_COMMAND_TAGS = {"M": "moveTo", "L": "lnTo", "C": "cubicBezTo"}


def _resolve_color(color: Optional[str], style: Style) -> Optional[str]:
    return {SHAPE_FILL: style.fill, SHAPE_STROKE: style.stroke}.get(color, color)


def _add_geometry(parent: ET._Element, paths: Sequence[Tuple[List[tuple], Dict[str, str]]], w: float, h: float) -> None:
    """Add paths, which are commands and the attributes that say how to paint them."""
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
    for commands, attributes in paths:
        path = ET.SubElement(path_list, a("path"), **size, **attributes)
        for op, *values in commands:
            if op == "Z":
                ET.SubElement(path, a("close"))
                continue
            command = ET.SubElement(path, a(_COMMAND_TAGS[op]))
            for x, y in zip(values[::2], values[1::2]):
                ET.SubElement(command, a("pt"), x=str(int(px_to_emu(x))), y=str(int(px_to_emu(y))))


def _box_commands(x0: float, y0: float, x1: float, y1: float, radii: Sequence[float]) -> List[tuple]:
    """A box with a radius for each corner, clockwise from the top left."""
    commands: List[tuple] = []
    corners = ((x0, y0, 0, 1), (x1, y0, -1, 0), (x1, y1, 0, -1), (x0, y1, 1, 0))
    for (x, y, dx, dy), radius in zip(corners, radii):
        r = max(0.0, min(radius, x1 - x0, y1 - y0))
        commands.append(("L" if commands else "M", x + dx * r, y + dy * r))
        if r:
            # The curve leaves the corner at a right angle, and its control points are at 0.4477 of the radius
            k = 0.4477 * r
            commands.append(("C", x + dx * k, y + dy * k, x + dy * k, y - dx * k, x + dy * r, y - dx * r))
    return [*commands, ("Z",)]


def _fill_outline(
    properties: ET._Element, commands: List[tuple], style: Style, w: float, h: float, opacity: float = 1.0
) -> None:
    """Give an outline inside of a shape the fill of the shape. As in draw.io, a gradient covers only the outline."""
    direction = (style.gradient_direction or "").lower()
    axis = 0 if direction in ("east", "west") else 1
    size = (w, h)[axis]
    values = [point[axis] for outline in flatten(commands, shortest=2) for point in outline]
    if not (style.fill and style.gradient_color and size and values) or direction == "radial":
        add_shape_fill(properties, style, opacity)
        return
    gradient = Gradient(
        style.gradient_color, direction if direction in ("north", "east", "west") else "south",
        start=min(values) / size, end=max(values) / size,
    )
    add_part_gradient(properties, style.fill, gradient, opacity * style.fill_opacity)


def set_partly_filled_box(
    properties: ET._Element, shape: ShapeElement, is_header: bool, has_outline: bool = True
) -> None:
    """
    Make a swimlane a freeform, of which only the header or only the body is filled.

    PowerPoint blurs gradients with two stops at almost the same place, so they cannot be used for this.
    """
    w, h, header = shape.w, shape.h, shape.header
    size = min(header.size, h if header.horizontal else w)
    r = shape.adjustments[0] * min(w, h) if shape.preset == "roundRect" else 0.0
    if header.horizontal:
        boxes = (0.0, 0.0, w, size, (r, r, 0.0, 0.0)), (0.0, size, w, h, (0.0, 0.0, r, r))
    else:
        boxes = (0.0, 0.0, size, h, (r, 0.0, 0.0, r)), (size, 0.0, w, h, (0.0, r, r, 0.0))
    filled = _box_commands(*boxes[0 if is_header else 1])
    paths = [(filled, {"stroke": "0"})]
    if has_outline:
        paths.append((_box_commands(0.0, 0.0, w, h, (r, r, r, r)), {"fill": "none"}))
    properties.remove(properties.find(a("prstGeom")))
    _add_geometry(properties, paths, w, h)
    if is_header:
        _fill_outline(properties, filled, shape.style, w, h)
    else:
        add_fill(properties, header.body_fill, shape.style.fill_opacity)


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
    _add_geometry(properties, ((part.commands, {}),), w, h)

    color = _resolve_color(part.fill, style)
    if part.gradient and color:
        add_part_gradient(properties, color, part.gradient, part.fill_alpha * style.fill_opacity)
    elif part.fill == SHAPE_FILL:
        _fill_outline(properties, part.commands, style, w, h, part.fill_alpha)
    elif part.fill == GLASS_FILL:
        # The path starts at 40 % of the height of the glass, and the color ends at 60 %
        add_glass_fill(properties, 1.5 * px_to_emu(part.commands[0][2]) / px_to_emu(h), style.fill_opacity)
    else:
        add_fill(properties, color, part.fill_alpha * style.fill_opacity)

    line = ET.SubElement(properties, a("ln"), w=str(int(px_to_emu(part.stroke_width))))
    add_fill(line, _resolve_color(part.stroke, style), part.stroke_alpha * style.stroke_opacity)
    add_line_details(line, style, "dash" if part.dashed else None)
    return shp
