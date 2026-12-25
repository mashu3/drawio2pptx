"""
Adds shapes to slides.
"""
from typing import Optional

from lxml import etree as ET
from pptx.enum.shapes import MSO_CONNECTOR
from pptx.shapes.autoshape import AutoShapeType

from ..config import ConversionConfig
from ..data.lines import map_dash_pattern
from ..geom.units import px_to_emu
from ..logger import ConversionLogger
from ..model.intermediate import Label, ShapeElement, Style, Transform
from .connectors import add_line
from .images import add_image
from .text import write_label
from .vector_shape import add_vector_part
from .xml import a, add_color, add_fill, p, set_line

# Line width (px) of the sign in BPMN gateways
_SYMBOL_WIDTH = 8 / 3


def _set_name(shape, kind: str, element_id: Optional[str], suffix: str = "") -> None:
    if element_id:
        shape.name = f"drawio2pptx:{kind}:{element_id}{suffix}"


def add_text_box(shapes, label: Label, x: float, y: float, config: ConversionConfig):
    """Add a label in a text box of its own. The position is the one of the element that the label belongs to."""
    box = shapes.add_textbox(*map(px_to_emu, (x + label.x, y + label.y, label.w, label.h)))
    box.fill.background()
    box.line.fill.background()
    write_label(box.text_frame, label, config)
    return box


class ShapeWriter:
    """Writes shapes with their label, image and additional lines."""

    def __init__(self, config: ConversionConfig, logger: Optional[ConversionLogger] = None):
        self.config = config
        self.logger = logger

    def add(self, shapes, shape: ShapeElement):
        """Add a shape to a slide. Returns what connectors should be attached to."""
        if shape.w <= 0 or shape.h <= 0:
            return None
        if shape.preset == "line":
            return self._add_line(shapes, shape)

        result = self._add_parts(shapes, shape) if shape.parts else self._add_preset(shapes, shape)
        label = shape.label
        # Mirroring a shape in PowerPoint mirrors its text too, so the label needs its own box
        flipped = shape.transform.flip_h or shape.transform.flip_v
        if label and label.inside and not flipped:
            write_label(result.text_frame, label, self.config)
        if shape.header and shape.header.line and shape.style.stroke:
            self._add_divider(shapes, shape)
        if shape.symbol == "plus":
            self._add_plus(shapes, shape)

        if shape.picture:
            picture = self._add_picture(shapes, shape)
            if picture is not None and (shape.picture.w, shape.picture.h) == (shape.w, shape.h):
                result = picture
        if label and not label.inside:
            _set_name(add_text_box(shapes, label, shape.x, shape.y, self.config), "shape-label", shape.id)
        elif label and flipped:
            _set_name(add_text_box(shapes, label, shape.x, shape.y, self.config), "shape-text-overlay", shape.id)
        return result

    @staticmethod
    def _add_line(shapes, shape: ShapeElement):
        if shape.w >= shape.h:
            y = shape.y + shape.h / 2
            line = add_line(shapes, (shape.x, y), (shape.x + shape.w, y), shape.style)
        else:
            x = shape.x + shape.w / 2
            line = add_line(shapes, (x, shape.y), (x, shape.y + shape.h), shape.style)
        _set_name(line, "line", shape.id)
        return line

    def _add_preset(self, shapes, shape: ShapeElement):
        """Add one of PowerPoint's own shapes."""
        result = shapes.add_shape(
            AutoShapeType.id_from_prst(shape.preset), *map(px_to_emu, (shape.x, shape.y, shape.w, shape.h))
        )
        _set_name(result, "shape", shape.id)
        for index, value in enumerate(shape.adjustments):
            result.adjustments[index] = value
        self._transform(result, shape.transform)

        style, properties = shape.style, result._element.spPr
        if shape.header and style.fill and style.fill != shape.header.body_fill:
            self._add_header_fill(properties, shape)
        else:
            add_fill(properties, style.fill, style.fill_opacity)
        set_line(result, style.stroke, style.stroke_width, style.stroke_opacity, map_dash_pattern(style.dash))
        result.shadow.inherit = style.has_shadow
        if shape.preset == "cube":
            # Seen from the same side as in draw.io
            scene = ET.SubElement(properties, a("scene3d"))
            ET.SubElement(scene, a("camera"), prst="isometricLeftDown")
            ET.SubElement(scene, a("lightRig"), rig="threePt", dir="t")
        return result

    def _add_parts(self, shapes, shape: ShapeElement):
        """Draw the parts of a shape as freeforms, grouped if there is more than one."""
        if len(shape.parts) > 1:
            group = shapes.add_group_shape()
            _set_name(group, "shape-group", shape.id)
            shapes = group.shapes
        first = None
        for index, part in enumerate(shape.parts):
            result = add_vector_part(shapes, part, shape.style, shape.x, shape.y, shape.w, shape.h)
            self._transform(result, shape.transform)
            result.shadow.inherit = shape.style.has_shadow and index == 0
            if first is None:
                first = result
                _set_name(result, "shape", shape.id)
            else:
                _set_name(result, "shape-part", shape.id, f":{index}")
        return first

    @staticmethod
    def _transform(result, transform: Transform) -> None:
        if transform.rotation:
            result.rotation = transform.rotation
        frame = result._element.spPr.find(a("xfrm"))
        if transform.flip_h:
            frame.set("flipH", "1")
        if transform.flip_v:
            frame.set("flipV", "1")

    @staticmethod
    def _add_header_fill(properties: ET._Element, shape: ShapeElement) -> None:
        """Color the header of a swimlane and its body: a gradient that changes at once between them."""
        header = shape.header
        ratio = min(1.0, max(0.0, header.size / (shape.h if header.horizontal else shape.w)))
        position = int(ratio * 100000)
        gradient = ET.SubElement(properties, a("gradFill"), rotWithShape="1")
        stops = ET.SubElement(gradient, a("gsLst"))
        for stop, color in ((max(0, position - 1), shape.style.fill), (min(100000, position + 1), header.body_fill)):
            add_color(ET.SubElement(stops, a("gs"), pos=str(stop)), color, shape.style.fill_opacity)
        ET.SubElement(gradient, a("lin"), ang="5400000" if header.horizontal else "0", scaled="1")

    @staticmethod
    def _add_divider(shapes, shape: ShapeElement) -> None:
        """Draw the line between the header of a swimlane and its body."""
        header, style = shape.header, shape.style
        if header.horizontal:
            start = (shape.x, shape.y + header.size)
            end = (shape.x + shape.w, start[1])
        else:
            start = (shape.x + header.size, shape.y)
            end = (start[0], shape.y + shape.h)
        divider = add_line(shapes, start, end, Style(
            stroke=style.stroke, stroke_width=style.stroke_width, stroke_opacity=style.stroke_opacity,
            has_shadow=style.has_shadow,
        ))
        _set_name(divider, "swimlane-divider", shape.id)

    @staticmethod
    def _add_plus(shapes, shape: ShapeElement) -> None:
        """Draw the sign of a parallel gateway."""
        x, y, size = shape.x + shape.w / 2, shape.y + shape.h / 2, min(shape.w, shape.h) / 4
        for name, ends in (("h", (x - size, y, x + size, y)), ("v", (x, y - size, x, y + size))):
            line = shapes.add_connector(MSO_CONNECTOR.STRAIGHT, *map(px_to_emu, ends))
            set_line(line, shape.style.stroke or "000000", _SYMBOL_WIDTH)
            line.shadow.inherit = False
            line._element.remove(line._element.find(p("style")))
            _set_name(line, f"bpmn-symbol-{name}", shape.id)

    def _add_picture(self, shapes, shape: ShapeElement):
        try:
            picture = add_image(shapes, shape, self.config)
        except Exception as e:  # The many kinds of broken images raise all kinds of errors
            picture = None
            if self.logger:
                self.logger.debug(f"Failed to add image: {e}")
        if picture is not None:
            _set_name(picture, "shape-image", shape.id)
        elif self.logger:
            source = shape.picture.source
            self.logger.warn_image_failed(shape.id, f"{source[:40]}..." if source.startswith("data:") else source)
        return picture
