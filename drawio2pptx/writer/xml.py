"""
Helpers for the parts of DrawingML that python-pptx has no functions for.
"""
import math
from typing import List, Optional, Tuple

from lxml import etree as ET

from ..data.lines import FILL_PATTERNS, map_dash_pattern
from ..geom.units import px_to_emu, px_to_pt
from ..model.intermediate import Gradient, Shadow, Style

_NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
_NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main"
_NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

_GRADIENT_ANGLES = {"east": 0, "south": 90, "west": 180, "north": 270}

# How far (of 255) a color may be from the one in draw.io before a gradient gets another stop
_VISIBLE = 15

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


def add_shape_fill(
    parent: ET._Element, style: Style, opacity: float = 1.0, size: Tuple[float, float] = (1.0, 1.0), preset: str = "",
) -> None:
    """
    Add the fill of a shape: a plain color, a gradient or a hatching.

    Radial gradients depend on the size of the shape, and on which of PowerPoint's own shapes it is.
    """
    opacity *= style.fill_opacity
    if style.fill and style.gradient_color:
        _add_gradient(parent, style, opacity, size, preset == "ellipse")
    elif style.fill and style.fill_pattern:
        pattern = ET.SubElement(parent, a("pattFill"), prst=FILL_PATTERNS.get(style.fill_pattern, "wdUpDiag"))
        add_color(ET.SubElement(pattern, a("fgClr")), style.fill, opacity)
        add_color(ET.SubElement(pattern, a("bgClr")), "FFFFFF", opacity)
    else:
        add_fill(parent, style.fill, opacity)


Stop = Tuple[float, Tuple[float, ...], float]  # Position (0 to 1), red, green and blue (0 to 255), opacity


def _to_light(value: float) -> float:
    value /= 255
    return value / 12.92 if value <= 0.04045 else ((value + 0.055) / 1.055) ** 2.4


def _from_light(light: float) -> float:
    return 255 * (light * 12.92 if light <= 0.0031308 else 1.055 * light ** (1 / 2.4) - 0.055)


def _mix_stops(first: Stop, last: Stop) -> List[Stop]:
    """
    Return the stops that are needed between two others, without the last one.

    PowerPoint mixes the light of colors, which makes the middle of a gradient brighter than in browsers.
    """
    middle = [(a + b) / 2 for a, b in zip(first[1], last[1])]
    shown = [_from_light((_to_light(a) + _to_light(b)) / 2) for a, b in zip(first[1], last[1])]
    if max(abs(a - b) for a, b in zip(middle, shown)) <= _VISIBLE:
        return [first]
    stop = ((first[0] + last[0]) / 2, tuple(middle), (first[2] + last[2]) / 2)
    return _mix_stops(first, stop) + _mix_stops(stop, last)


def _add_stops(gradient: ET._Element, first: Tuple[float, str, float], last: Tuple[float, str, float]) -> None:
    """Add the colors of a gradient. Both ends are a position (0 to 1), a color and an opacity."""
    ends = [(position, tuple(bytes.fromhex(color)), opacity) for position, color, opacity in (first, last)]
    stops = ET.SubElement(gradient, a("gsLst"))
    for position, values, opacity in [*_mix_stops(*ends), ends[1]]:
        color = "".join(f"{round(value):02X}" for value in values)
        add_color(ET.SubElement(stops, a("gs"), pos=str(round(position * 100000))), color, opacity)


def add_glass_fill(parent: ET._Element, opacity: float) -> None:
    """Add a white that fades out downwards."""
    gradient = ET.SubElement(parent, a("gradFill"), rotWithShape="1")
    _add_stops(gradient, (0.0, "FFFFFF", 0.9 * opacity), (1.0, "FFFFFF", 0.1 * opacity))
    ET.SubElement(gradient, a("lin"), ang="5400000", scaled="0")


def add_part_gradient(parent: ET._Element, color: str, gradient: Gradient, opacity: float) -> None:
    """Add the gradient of a part. PowerPoint fits gradients to the outline that is filled, not to the whole shape."""
    element = ET.SubElement(parent, a("gradFill"), rotWithShape="1")
    ends = [(color, gradient.start_opacity * opacity), (gradient.color, gradient.end_opacity * opacity)]
    if gradient.direction in ("north", "west"):
        ends.reverse()
    _add_stops(element, (0.0, *ends[0]), (1.0, *ends[1]))
    angle = "0" if gradient.direction in ("east", "west") else "5400000"
    ET.SubElement(element, a("lin"), ang=angle, scaled="0")


def _add_gradient(
    parent: ET._Element, style: Style, opacity: float, size: Tuple[float, float], is_ellipse: bool,
) -> None:
    gradient = ET.SubElement(parent, a("gradFill"), rotWithShape="1")
    direction = (style.gradient_direction or "").lower()
    end = 1.0
    if direction == "radial" and not is_ellipse:
        # In draw.io, the last color starts at an ellipse that touches the sides. PowerPoint only has circles, up to
        # the corners. This one has the same area as the ellipse
        end = math.sqrt(size[0] * size[1]) / math.hypot(*size)
    _add_stops(gradient, (0.0, style.fill, opacity), (end, style.gradient_color, opacity))
    if direction == "radial":
        path = ET.SubElement(gradient, a("path"), path="shape" if is_ellipse else "circle")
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


_DASHES = (3.0, 3.0)  # The dashes of draw.io, in line widths
MAX_LINE_WIDTH = 20116800  # PowerPoint cannot open files with wider lines


def write_line(line: ET._Element, style: Style) -> None:
    """Fill in the empty element of a line."""
    if style.stroke is not None and style.stroke_width > 0:
        line.set("w", str(min(int(px_to_pt(style.stroke_width)), MAX_LINE_WIDTH)))
    add_fill(line, style.stroke, style.stroke_opacity)
    if style.stroke is not None:
        add_line_details(line, style, style.stroke_width, map_dash_pattern(style.dash))


def add_line_details(line: ET._Element, style: Style, width: float, dash: Optional[str]) -> None:
    """Add the dashes, ends and corners of a line. Without a pattern of its own, it gets the given dashes."""
    if style.line_cap:
        line.set("cap", {"round": "rnd", "square": "sq"}[style.line_cap])
    if dash and dash != "solid":
        pattern = style.dash_pattern
        if style.line_cap:
            # The ends make dashes longer, but PowerPoint counts them as a part of the dashes
            pattern = [max(size + (-1 if i % 2 else 1), 0.0) for i, size in enumerate(pattern or _DASHES)]
        if pattern:
            dashes = ET.SubElement(line, a("custDash"))
            for length, gap in zip(pattern[::2], pattern[1::2]):
                ET.SubElement(dashes, a("ds"), d=str(int(length * 100000)), sp=str(int(gap * 100000)))
        else:
            ET.SubElement(line, a("prstDash"), val=dash)
    join = style.line_join or ("miter" if width > 1 else None)  # On thin lines, corners look the same
    if join:
        ET.SubElement(line, a(join), **({"lim": "800000"} if join == "miter" else {}))


# How much larger the blur of PowerPoint has to be to spread as far as the one of draw.io
_BLUR_SCALE = 2.8


def add_shadow(effects: ET._Element, shadow: Shadow) -> None:
    """Add a shadow to a list of effects."""
    effect = ET.SubElement(
        effects, a("outerShdw"),
        blurRad=str(int(px_to_emu(shadow.blur * _BLUR_SCALE))), dist=str(int(px_to_emu(math.hypot(shadow.dx, shadow.dy)))),
        dir=str(round(math.degrees(math.atan2(shadow.dy, shadow.dx)) * 60000) % (360 * 60000)),
        algn="ctr", rotWithShape="0",
    )
    add_color(effect, shadow.color, shadow.opacity)


def set_shadow(shape, shadow: Optional[Shadow]) -> None:
    """Set the shadow of a python-pptx shape or connector. Without one, it does not get the one of the theme."""
    shape.shadow.inherit = False
    if shadow is not None:
        add_shadow(shape._element.spPr.find(a("effectLst")), shadow)
