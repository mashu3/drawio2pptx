"""
Adds shapes to slides.
"""
from dataclasses import replace
from typing import Optional

from pptx.enum.shapes import MSO_SHAPE
from pptx.shapes.autoshape import AutoShapeType

from ..config import ConversionConfig
from ..geom.perimeter import rotate
from ..geom.units import px_to_emu
from ..logger import ConversionLogger
from ..model.intermediate import SHAPE_FILL, BaseElement, Label, ShapeElement, Style, Transform
from ..untrusted import clean_text
from .connectors import add_line
from .images import add_image, rotate_with
from .shape_ids import add_group
from .sketch import sketch_line
from .text import is_web_link, write_label
from .text_area import Insets, text_area_insets
from .vector_shape import add_vector_part, set_partly_filled_box
from .xml import a, add_fill, add_shape_fill, set_line, set_shadow


def _set_name(shape, kind: str, element_id: Optional[str], suffix: str = "", default: str = "") -> None:
    """Name a shape after its cell. Without an id, it gets the default with a number, or keeps its name."""
    if element_id:
        shape.name = f"drawio2pptx:{kind}:{element_id}{suffix}"
    elif default:
        shape.name = f"{default} {shape.shape_id - 1}"


def _border_style(label: Label) -> Style:
    # The dashes of browsers
    dashes = [1.0, 1.0] if label.border_dash == "dotted" else [3.0, 2.0] if label.border_width < 3 else [2.0, 1.0]
    return Style(
        stroke=label.border, stroke_width=label.border_width, stroke_opacity=label.opacity, dash=label.border_dash,
        dash_pattern=dashes if label.border_dash else [],
    )


def add_text_box(shapes, label: Label, x: float, y: float, config: ConversionConfig):
    """Add a label in a text box of its own. The position is the one of the element that the label belongs to."""
    box = shapes.add_textbox(*map(px_to_emu, (x + label.x, y + label.y, label.w, label.h)))
    if label.fill:
        properties = box._element.spPr
        for node in properties.findall(a("noFill")):
            properties.remove(node)
        add_fill(properties, label.fill, label.opacity)
    else:
        box.fill.background()
    if label.border:
        set_line(box, _border_style(label))
    else:
        box.line.fill.background()
    write_label(box.text_frame, label, config)
    return box


def _has_two_fills(shape: ShapeElement) -> bool:
    """Whether the header of a swimlane has another fill than its body, so that it is a freeform."""
    style = shape.style
    return shape.header is not None and (
        style.fill != shape.header.body_fill or bool(style.fill and style.gradient_color)
    )


def _is_covering(shape: ShapeElement) -> bool:
    """Whether the only drawing of a shape, or the one behind all others, has a fill that nothing shines through."""
    style, part = shape.style, shape.parts[0] if shape.parts else None
    if part is None:
        return bool(style.fill) and style.fill_opacity >= 1  # The text of a swimlane is on its header
    is_filled = part.fill is not None and (part.fill != SHAPE_FILL or style.fill is not None)
    fading = min(part.gradient.start_opacity, part.gradient.end_opacity) if part.gradient else 1.0
    return is_filled and style.fill_opacity * part.fill_alpha * fading >= 1


def _shades_text(shape: ShapeElement) -> bool:
    """Whether PowerPoint would give the text of a shape a shadow too, as it does unless a fill covers it."""
    if not shape.style.shadow or len(shape.parts) > 1:
        return False  # Of several parts, only the first one has a shadow, and only the last one has the text
    return _is_visible(shape) and not _is_covering(shape)


def _is_visible(shape: ShapeElement) -> bool:
    style = shape.style
    return bool(shape.parts or style.fill or style.stroke or shape.header and shape.header.body_fill)


def _get_own_insets(shape: ShapeElement) -> Insets:
    """What the PowerPoint shape keeps free around its text. Freeforms use their whole bounds."""
    if shape.parts or _has_two_fills(shape):
        return (0.0, 0.0, 0.0, 0.0)
    return text_area_insets(shape.preset, shape.adjustments, shape.w, shape.h)


class ShapeWriter:
    """Writes shapes with their label, image and additional lines."""

    def __init__(self, config: ConversionConfig, logger: Optional[ConversionLogger] = None):
        self.config = config
        self.logger = logger

    def add(self, shapes, shape: ShapeElement):
        """Add a shape to a slide. Returns what connectors should be attached to."""
        if shape.w <= 0 or shape.h <= 0:
            return None
        if shape.preset in ("line", "upright-line"):
            return self._add_line(shapes, shape)

        picture, style = shape.picture, shape.style
        is_framed = picture is not None and picture.framed
        if is_framed:
            shape = replace(shape, style=replace(style, stroke=None))
        covered_by = picture.covered_by if picture else 0
        if covered_by:
            back, front = shape.parts[:-covered_by], shape.parts[-covered_by:]
            result, _ = self._add_parts(shapes, replace(shape, parts=back))
            self._add_picture(shapes, shape)
            _, text_shape = self._add_parts(shapes, replace(shape, parts=front), len(back))
        elif shape.parts:
            result, text_shape = self._add_parts(shapes, shape)
        else:
            result = text_shape = self._add_preset(shapes, shape)
        label = shape.label
        # Mirroring a shape in PowerPoint mirrors its text too, so the label needs its own box
        is_apart = shape.transform.flip_h or shape.transform.flip_v or _shades_text(shape)
        if label and label.inside and not is_apart:
            write_label(text_shape.text_frame, label, self.config, _get_own_insets(shape))
        if shape.header and shape.header.line and shape.style.stroke:
            self._add_divider(shapes, shape)

        if picture and not covered_by:
            image = self._add_picture(shapes, shape)
            if image is not None and (picture.w, picture.h) == (shape.w, shape.h) and not picture.rotation:
                result = image
        if is_framed:
            # The border is in front of the image
            border = self._add_preset(shapes, replace(shape, header=None, style=replace(
                style, fill=None, gradient_color=None, fill_pattern=None, shadow=None,
            )))
            _set_name(border, "image-border", shape.id)
        for index, text in enumerate(shape.texts):
            self._add_part_text(shapes, shape, text, index)
        if label and (is_apart or not label.inside):
            self._add_label_box(shapes, shape, label, "shape-text-overlay" if label.inside else "shape-label")
        elif label:
            self.add_label_images(shapes, label, shape, shape.transform.rotation)
        return result

    def _add_part_text(self, shapes, shape: ShapeElement, text: Label, index: int) -> None:
        """Add a text that is part of the drawing of a shape. Its place is mirrored with the shape."""
        transform = shape.transform
        x = shape.w - text.x - text.w if transform.flip_h else text.x
        y = shape.h - text.y - text.h if transform.flip_v else text.y
        self._add_label_box(shapes, shape, replace(text, x=x, y=y), "shape-text", f":{index}" if index else "")

    def _add_label_box(self, shapes, shape: ShapeElement, label: Label, kind: str, suffix: str = "") -> None:
        """Add a text of a shape in a box of its own. It turns with the shape, but is never mirrored."""
        rotation = shape.transform.rotation
        x, y = label.x, label.y
        if rotation % 360:
            x, y = rotate_with(x, y, label.w, label.h, shape.w, shape.h, rotation)
        box = add_text_box(shapes, replace(label, x=x, y=y), shape.x, shape.y, self.config)
        box.rotation = (rotation + label.rotation) % 360
        self.add_label_images(shapes, label, shape, rotation)
        _set_name(box, kind, shape.id, suffix)

    def add_label_images(self, shapes, label: Label, element: BaseElement, rotation: float = 0.0) -> None:
        """
        Put the images of a label on the spaces for them.

        Args:
            element: What the label belongs to, with its position
            rotation: Of the element, if the label turns with it
        """
        images = [run for paragraph in label.paragraphs for run in paragraph.runs if run.image]
        for index, run in enumerate(images):
            image = run.image
            x, y = label.x + image.x, label.y + image.y
            if rotation:
                # Texts without a shape turn around their position
                area = (element.w, element.h) if isinstance(element, ShapeElement) else (0.0, 0.0)
                x, y = rotate_with(x, y, image.w, image.h, *area, rotation)
            picture = self._add_picture(shapes, ShapeElement(
                id=element.id, x=element.x + x, y=element.y + y, w=image.w, h=image.h,
                transform=Transform(rotation - 90 if label.vertical else rotation), picture=replace(image, x=0.0, y=0.0),
            ), "label-image", f":{index}" if index else "")
            if picture is not None and run.link and is_web_link(run.link) and not element.link:
                picture.click_action.hyperlink.address = clean_text(run.link)

    def _add_line(self, shapes, shape: ShapeElement):
        """Add a line through the middle of an area. Lines cannot have text in PowerPoint, so it gets its own box."""
        x, y = center = (shape.x + shape.w / 2, shape.y + shape.h / 2)
        ends = ((shape.x, y), (shape.x + shape.w, y))
        if shape.preset == "upright-line":
            ends = ((x, shape.y), (x, shape.y + shape.h))
        line = add_line(shapes, *(rotate(end, shape.transform.rotation, center) for end in ends), shape.style)
        _set_name(line, "line", shape.id)
        if shape.label:
            self._add_label_box(shapes, shape, shape.label, "shape-label")
        return line

    def _add_preset(self, shapes, shape: ShapeElement, kind: str = "shape"):
        """Add one of PowerPoint's own shapes."""
        has_back = _has_two_fills(shape) and bool(shape.style.fill and shape.header.body_fill)
        # Without a fill of its own, the header would show the shadow of the body and of the text
        is_body_behind = has_back and shape.style.shadow is not None and shape.style.fill_opacity >= 1
        if is_body_behind:
            header = shape.header
            self._add_preset(shapes, replace(shape, header=None, style=replace(
                shape.style, fill=header.body_fill, fill_pattern=header.body_pattern, gradient_color=None, stroke=None,
            )), "swimlane-body")
        elif has_back:
            self._add_header(shapes, shape)
        result = shapes.add_shape(
            AutoShapeType.id_from_prst(shape.preset), *map(px_to_emu, (shape.x, shape.y, shape.w, shape.h))
        )
        _set_name(result, kind, shape.id, default="Shape")
        for index, value in enumerate(shape.adjustments):
            result.adjustments[index] = value
        self._transform(result, shape.transform)

        style, properties = shape.style, result._element.spPr
        if _has_two_fills(shape):
            set_partly_filled_box(properties, shape, is_header=is_body_behind or not shape.header.body_fill)
        else:
            add_shape_fill(properties, style, size=(shape.w, shape.h), preset=shape.preset)
        set_line(result, style)
        sketch_line(result, style)
        set_shadow(result, style.shadow if _is_visible(shape) and not is_body_behind else None)
        return result

    def _add_parts(self, shapes, shape: ShapeElement, start: int = 0):
        """
        Draw the parts of a shape as freeforms, grouped if there is more than one.

        Returns the first one, and the last one, which is for the text because it is in front of the others.

        Args:
            start: Number of the first part, if others are behind the image of the shape
        """
        if len(shape.parts) > 1:
            group, shapes = add_group(shapes)
            _set_name(group, "shape-group", shape.id, f":{start}" if start else "")
        first = None
        for index, part in enumerate(shape.parts, start):
            result = add_vector_part(shapes, part, shape.style, shape.x, shape.y, shape.w, shape.h)
            self._transform(result, shape.transform)
            if part.stroke:
                sketch_line(result, shape.style)
            set_shadow(result, shape.style.shadow if index == 0 else None)
            first = first or result
            kind, suffix = ("shape-part", f":{index}") if index else ("shape", "")
            _set_name(result, kind, shape.id, suffix, "Freeform")
        if len(shape.parts) > 1:
            group._element.recalculate_extents()
        return first, result

    @staticmethod
    def _transform(result, transform: Transform) -> None:
        if transform.rotation % 360:
            result.rotation = transform.rotation
        frame = result._element.spPr.find(a("xfrm"))
        if transform.flip_h:
            frame.set("flipH", "1")
        if transform.flip_v:
            frame.set("flipV", "1")

    def _add_header(self, shapes, shape: ShapeElement) -> None:
        """Draw the background of the header of a swimlane whose body has another color."""
        result = shapes.add_shape(MSO_SHAPE.RECTANGLE, *map(px_to_emu, (shape.x, shape.y, shape.w, shape.h)))
        _set_name(result, "swimlane-header", shape.id, default="Freeform")
        self._transform(result, shape.transform)
        set_partly_filled_box(result._element.spPr, shape, is_header=True, has_outline=False)
        set_line(result, Style())
        set_shadow(result, None)

    @staticmethod
    def _add_divider(shapes, shape: ShapeElement) -> None:
        """Draw the line between the header of a swimlane and its body."""
        header, style = shape.header, shape.style
        transform, center = shape.transform, (shape.x + shape.w / 2, shape.y + shape.h / 2)
        if header.horizontal:
            y = shape.y + (shape.h - header.size if transform.flip_v else header.size)
            ends = ((shape.x, y), (shape.x + shape.w, y))
        else:
            x = shape.x + (shape.w - header.size if transform.flip_h else header.size)
            ends = ((x, shape.y), (x, shape.y + shape.h))
        divider = add_line(shapes, *(rotate(end, transform.rotation, center) for end in ends), Style(
            stroke=style.stroke, stroke_width=style.stroke_width, stroke_opacity=style.stroke_opacity,
            dash=style.dash, dash_pattern=style.dash_pattern, sketch=style.sketch,
        ))
        _set_name(divider, "swimlane-divider", shape.id)

    def _add_picture(self, shapes, shape: ShapeElement, kind: str = "shape-image", suffix: str = ""):
        try:
            picture = add_image(shapes, shape, self.config)
        except Exception as e:  # The many kinds of broken images raise all kinds of errors
            picture = None
            if self.logger:
                self.logger.debug(f"Failed to add image: {e}")
        if picture is not None:
            _set_name(picture, kind, shape.id, suffix)
        elif self.logger:
            source = shape.picture.source
            self.logger.warn_image_failed(shape.id, f"{source[:40]}..." if source.startswith("data:") else source)
        return picture
