"""
Turns connector paths into native PowerPoint connectors and attaches them to shapes,
so that connectors follow when a shape is moved in PowerPoint.
"""
import math
from typing import List, Tuple

from lxml import etree as ET

from ..geom.units import px_to_emu

_NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
_NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main"

Point = Tuple[float, float]

# Segments of an orthogonal path are allowed to be this much (px) off the axis.
_AXIS_TOLERANCE = 0.5
# Connector geometry is relative to its size, which therefore must not be zero (EMU).
_MIN_SIZE = 1270

# Connection sites of PowerPoint's preset shapes, in the order of their index, as fractions of
# the shape's width and height. Values follow from presetShapeDefinitions.xml of the OOXML standard.
_FOUR_SIDES = ((0.5, 0), (0, 0.5), (0.5, 1), (1, 0.5))
_ELLIPSE = ((0.5, 0), (0.15, 0.15), (0, 0.5), (0.15, 0.85), (0.5, 1), (0.85, 0.85), (1, 0.5), (0.85, 0.15))
_SITES = {
    "can": ((0.5, 0.25), (0.5, 0), (0, 0.5), (0.5, 1), (1, 0.5)),
    "cloud": ((1, 0.5), (0.5, 1), (0, 0.5), (0.5, 0.06)),
    "cube": ((0.6, 0), (0.4, 0.25), (0, 0.62), (0.4, 1), (0.79, 0.62), (1, 0.38)),
    "ellipse": _ELLIPSE,
    "flowChartInputOutput": ((0.6, 0), (0.5, 0), (0.1, 0.5), (0.4, 1), (0.5, 1), (0.9, 0.5)),
    "hexagon": ((1, 0.5), (0.79, 1), (0.21, 1), (0, 0.5), (0.21, 0), (0.79, 0)),
    "octagon": ((1, 0.29), (1, 0.71), (0.76, 1), (0.24, 1), (0, 0.71), (0, 0.29), (0.24, 0), (0.76, 0)),
    "parallelogram": ((0.5, 0), (0.6, 0), (0.9, 0.5), (0.4, 1), (0.5, 1), (0.1, 0.5)),
    "pentagon": ((0.5, 0), (0, 0.38), (0.19, 1), (0.5, 1), (0.81, 1), (1, 0.38)),
    "rtTriangle": ((0, 0), (0, 0.5), (0, 1), (0.5, 1), (1, 1), (0.5, 0.5)),
    "smileyFace": _ELLIPSE,
    "star5": ((0.5, 0), (0, 0.38), (0.19, 1), (0.81, 1), (1, 0.38)),
    "star6": ((1, 0.25), (1, 0.75), (0.5, 1), (0, 0.75), (0, 0.25), (0.5, 0)),
    "star8": ((1, 0.5), (0.85, 0.85), (0.5, 1), (0.15, 0.85), (0, 0.5), (0.15, 0.15), (0.5, 0), (0.85, 0.15)),
    "triangle": ((0.5, 0), (0.25, 0.5), (0, 1), (0.5, 1), (1, 1), (0.75, 0.5)),
}


def _a(tag: str) -> str:
    return f"{{{_NS_A}}}{tag}"


def set_elbow_geometry(connector, points: List[Point], curved: bool) -> bool:
    """
    Give a python-pptx connector the shape of an orthogonal path (px).

    PowerPoint has elbow connectors with two to five segments. Returns False, and changes
    nothing, if the path has another number of segments or is not orthogonal.
    """
    segments = len(points) - 1
    if not 2 <= segments <= 5:
        return False
    starts_horizontal = abs(points[1][1] - points[0][1]) <= _AXIS_TOLERANCE
    for index, (start, end) in enumerate(zip(points, points[1:])):
        across = 1 if (index % 2 == 0) == starts_horizontal else 0
        if abs(end[across] - start[across]) > _AXIS_TOLERANCE:
            return False

    # PowerPoint's path runs from the top left to the bottom right corner and starts to the right.
    # "along" is the direction of the first segment. Rotating by 90 degrees makes it point down,
    # and the other direction, "across", to the left.
    along, across = (0, 1) if starts_horizontal else (1, 0)
    emu = [(int(px_to_emu(x)), int(px_to_emu(y))) for x, y in points]
    start, end = emu[0], emu[-1]
    flip_along = end[along] < start[along]
    backwards = end[across] < start[across]
    flip_across = backwards if starts_horizontal else not backwards
    width = max(abs(end[along] - start[along]), _MIN_SIZE)
    height = max(abs(end[across] - start[across]), _MIN_SIZE)

    # Corners between the first and the last segment, relative to the size
    adjustments = []
    for index in range(1, segments - 1):
        axis, size, reverse = (along, width, flip_along) if index % 2 else (across, height, backwards)
        distance = emu[index][axis] - start[axis]
        adjustments.append(round((-distance if reverse else distance) / size * 100000))

    center_x, center_y = (start[0] + end[0]) / 2, (start[1] + end[1]) / 2
    properties = connector._element.spPr
    transform = properties.find(_a("xfrm"))
    transform.attrib.clear()
    if not starts_horizontal:
        transform.set("rot", "5400000")
    if flip_along:
        transform.set("flipH", "1")
    if flip_across:
        transform.set("flipV", "1")
    transform.find(_a("off")).set("x", str(round(center_x - width / 2)))
    transform.find(_a("off")).set("y", str(round(center_y - height / 2)))
    transform.find(_a("ext")).set("cx", str(width))
    transform.find(_a("ext")).set("cy", str(height))

    geometry = properties.find(_a("prstGeom"))
    geometry.set("prst", f"{'curved' if curved else 'bent'}Connector{segments}")
    values = geometry.find(_a("avLst"))
    if values is None:
        values = ET.SubElement(geometry, _a("avLst"))
    for index, value in enumerate(adjustments, 1):
        ET.SubElement(values, _a("gd"), name=f"adj{index}", fmla=f"val {value}")
    return True


def _connection_sites(shape) -> List[Point]:
    """Positions (EMU) of the connection sites of a python-pptx shape, by index."""
    properties = shape._element.spPr
    preset = properties.find(_a("prstGeom"))
    sites = _SITES.get(preset.get("prst"), _FOUR_SIDES) if preset is not None else _FOUR_SIDES
    transform = properties.find(_a("xfrm"))
    angle = math.radians(shape.rotation)
    positions = []
    for x, y in sites:
        x = (0.5 - x if transform.get("flipH") == "1" else x - 0.5) * shape.width
        y = (0.5 - y if transform.get("flipV") == "1" else y - 0.5) * shape.height
        positions.append((
            shape.left + shape.width / 2 + x * math.cos(angle) - y * math.sin(angle),
            shape.top + shape.height / 2 + x * math.sin(angle) + y * math.cos(angle),
        ))
    return positions


def attach_connector(connector, points: List[Point], source, target) -> None:
    """
    Attach the ends of a python-pptx connector to the nearest connection sites of two shapes
    (None leaves an end free). The path does not change until a shape is moved.
    """
    properties = connector._element.find(f"{{{_NS_P}}}nvCxnSpPr/{{{_NS_P}}}cNvCxnSpPr")
    for tag, shape, (x, y) in (("stCxn", source, points[0]), ("endCxn", target, points[-1])):
        if shape is None:
            continue
        end = (px_to_emu(x), px_to_emu(y))
        distances = [math.dist(end, site) for site in _connection_sites(shape)]
        ET.SubElement(properties, _a(tag), id=str(shape.shape_id), idx=str(distances.index(min(distances))))
