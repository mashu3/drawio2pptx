"""
Turns the vertices of draw.io into shapes of the intermediate model.
"""
import re
from dataclasses import replace
from typing import Mapping, Optional, Tuple

from lxml import etree as ET

from ..data.shapes import corner_radius, shape_size, style_number, swimlane_radius
from ..fonts import DRAWIO_DEFAULT_FONT_FAMILY
from ..geom.perimeter import Outline, Rect
from ..media.image_utils import normalize_image_path
from ..model.intermediate import (
    GLASS_FILL, SHAPE_FILL, SHAPE_STROKE, Header, Label, Picture, ShapeElement, TextElement, TextParagraph, TextRun,
    Transform,
)
from .clipping import clip_picture
from .geometry import PageCells, get_absolute_position, parse_geometry
from .frames import (
    DIRECTION_ANGLES, box_parts, headless_parts, needs_parts, swimlane_parts, turn_box, turn_parts, turned_size,
)
from .label_images import place_images
from .labels import build_label, fit_label, is_text_within
from .resolver import ShapeResolver
from .style import StyleExtractor
from .text import TextReader, estimate_text_size

# Where a line may break: at white space, and next to any Chinese, Japanese or Korean character
_LINE_BREAK_RE = re.compile("[\\s\u3000-\u30ff\u3400-\u9fff\uac00-\ud7af\uf900-\ufaff\uff00-\uffef\U00020000-\U0003ffff]")


def build_transform(style: Mapping[str, str]) -> Transform:
    """Rotation and mirroring of a shape. Its direction is part of its drawing."""
    return Transform(
        rotation=style_number(style, "rotation", 0.0), flip_h=style.get("flipH") == "1", flip_v=style.get("flipV") == "1"
    )


def _place_icon(style: Mapping[str, str], w: float, h: float) -> Tuple[float, float, float, float]:
    """x, y, width and height of the image inside a box."""
    width, height = style_number(style, "imageWidth", 24.0), style_number(style, "imageHeight", 24.0)
    gap = style_number(style, "spacing", 2.0) + 5.0
    x = {"center": (w - width) / 2, "right": w - width - gap}.get(style.get("imageAlign", ""), gap)
    y = {"top": gap, "bottom": h - height - gap}.get(style.get("imageVerticalAlign", ""), (h - height) / 2)
    return (x, y, width, height)


_TITLE_ICON = 16.0  # Size of the image in the title of a swimlane
_SMALLEST_ICON = 0.01  # Smaller images (px) are left out


def _get_icon_area(
    shape_type: str, style: Mapping[str, str], w: float, h: float,
) -> Optional[Tuple[float, float, float, float]]:
    """Where a shape shows its image, before it is turned by its direction. None if it shows none, like most shapes."""
    if shape_type == "image":
        return (0.0, 0.0, w, h)
    if shape_type in ("swimlane", "table"):
        if shape_type == "table" and shape_size(shape_type, style, "startSize") <= 0:
            return None
        return (0.0 if style.get("horizontal", "1") == "0" else w - _TITLE_ICON, 0.0, _TITLE_ICON, _TITLE_ICON)
    if shape_type == "label" or (shape_type == "rectangle" and style.get("shape", "label") == "label"):
        return _place_icon(style, w, h)
    return None


class ShapeReader:
    """Reads vertices."""

    def __init__(self, style_extractor: StyleExtractor, text_reader: TextReader, resolver: ShapeResolver):
        self.style_extractor = style_extractor
        self.text_reader = text_reader
        self.resolver = resolver

    def read(self, cell: ET.Element, cells: PageCells) -> Optional[Tuple[Optional[ShapeElement], Outline]]:
        """
        Return the shape of a cell, and its outline for the connectors.

        The shape is None if it has no size, and the result is None if the cell has no geometry.
        """
        geometry = parse_geometry(cell)
        if geometry is None:
            return None
        _, _, w, h = geometry
        x, y = get_absolute_position(cell, geometry[0], geometry[1], cells)
        shape_type = self.style_extractor.extract_shape_type(cell)
        values = self.style_extractor.extract_style_values(cell.get("style", ""))
        outline = Outline(Rect(x, y, w, h), shape_type, values)
        shape = self._build_shape(cell, cells, outline) if w > 0 and h > 0 else None
        return shape, outline

    def _build_shape(self, cell: ET.Element, cells: PageCells, outline: Outline) -> ShapeElement:
        (x, y, w, h), shape_type, values = outline.area, outline.shape_type, outline.style
        shape = ShapeElement(
            id=cell.get("id"), link=cell.get("link"), x=x, y=y, w=w, h=h,
            transform=build_transform(values), style=self.style_extractor.build_style(cell, cells.page),
        )
        image = values.get("image")
        # Only shape=image is an image. Boxes and swimlanes keep their look and show a small icon
        is_image = bool(image) and shape_type == "image"
        size = turned_size(values, w, h)
        area = _get_icon_area(shape_type, values, *size) if image else None
        if area and min(area[2:]) >= _SMALLEST_ICON:
            shape.picture = Picture(
                normalize_image_path(image), *area, stretch=not is_image or values.get("imageAspect") == "0",
                opacity=self.style_extractor.extract_opacity(cell.get("style", ""))["fill"],
                rotation=DIRECTION_ANGLES.get(values.get("direction", ""), 0),
            )
            clip_picture(shape.picture, values, is_image)
            picture = shape.picture
            picture.x, picture.y, picture.w, picture.h = turn_box(values, area, w, h)
        if shape_type == "mxgraph.sap.icon" and values.get("SAPIcon"):
            shape.picture = Picture(
                normalize_image_path(f"img/lib/sap/{values['SAPIcon']}.svg"), 0.2 * w, 0.2 * h, 0.6 * w, 0.6 * h
            )
        if is_image:
            shape.style.fill = shape.style.stroke = None
            shape.transform.flip_h |= values.get("imageFlipH") == "1"
            shape.transform.flip_v |= values.get("imageFlipV") == "1"
        else:
            parent = cells.find(cell.get("parent"))
            resolved = self.resolver.resolve(
                shape.id, shape_type, values, w, h, cell.get("value", ""),
                self.style_extractor.extract_style_values(parent.get("style", "")) if parent is not None else None,
            )
            shape.texts = resolved.texts
            shape.preset, shape.adjustments, shape.parts = resolved.preset, resolved.adjustments, resolved.parts
            if resolved.empty:
                shape.style.fill = shape.style.stroke = None
        if shape.preset == "line" and values.get("direction") in ("north", "south"):
            shape.preset = "upright-line"
        has_title = shape_type in ("swimlane", "table")
        title = 0.0
        if has_title:
            title = min(shape_size(shape_type, values, "startSize"), size[0 if values.get("horizontal") == "0" else 1])
        radius = 0.0
        if shape.preset == "rect" and not shape.parts and values.get("rounded") == "1":
            radius = swimlane_radius(values, *size, title) if title > 0 else corner_radius(values, w, h)
            if radius > 0 or not has_title:
                shape.preset = "roundRect"
                shape.adjustments = [min(radius / min(w, h), 0.5)]
        if shape.preset in ("rect", "roundRect", "ellipse") and not shape.parts:
            shape.style.line_cap = shape.style.line_join = None  # draw.io only uses them for other shapes
            if not has_title:
                shape.parts = turn_parts(box_parts(
                    shape.preset, values, *size, shape.style.stroke_width, bool(shape.style.fill),
                    self.style_extractor.color_parser.parse, shape_type in ("rectangle", "label"),
                ), values, w, h)
                self._finish_parts(shape, cell)
                if shape.parts and shape.picture:
                    shape.picture.covered_by = len(shape.parts) - 1  # Its footer and glass
        self._add_label(shape, cell, shape_type, values, is_image)
        picture = shape.picture
        if picture and shape.label and is_text_within(shape.label, picture.x, picture.y, picture.w, picture.h):
            shape.label.inside = False  # Its own box is in front of the image
        if is_image:
            # Behind the image
            shape.style.fill = self.style_extractor.color_parser.parse(values.get("imageBackground"))
            shape.style.stroke = self.style_extractor.color_parser.parse(values.get("imageBorder"))
            if picture:
                picture.framed = shape.style.stroke is not None
        if has_title:
            has_fill = shape.style.fill is not None
            body_fill = self.style_extractor.extract_swimlane_fill_color(cell)
            body_pattern = self.style_extractor.extract_fill_pattern(cell.get("style", ""), body_fill)
            if title > 0 and needs_parts(values, has_fill, title, radius):
                shape.parts = turn_parts(swimlane_parts(
                    values, *size, title, body_fill,
                    self.style_extractor.color_parser.parse(values.get("separatorColor")),
                    shape.style.stroke_width, has_fill, radius,
                ), values, w, h)
                self._finish_parts(shape, cell)
                if shape.picture and has_fill and values.get("glass") == "1":
                    shape.picture.covered_by = 1
            elif title > 0:
                shape.header = Header(
                    size=title,
                    horizontal=values.get("horizontal", "1") == "1",
                    line=values.get("swimlaneLine") != "0",
                    body_fill=body_fill,
                    body_pattern=body_pattern,
                )
            elif shape_type == "swimlane" and values.get("fixedHeader") == "0":
                shape.style.fill = shape.style.stroke = shape.picture = None  # draw.io only shows its text
            elif shape_type == "swimlane":
                shape.style.fill, shape.style.fill_pattern, shape.style.gradient_color = body_fill, body_pattern, None
                shape.preset, shape.adjustments = "rect", []
                if "0" in (values.get("swimlaneHead"), values.get("swimlaneBody")):
                    shape.parts = turn_parts(headless_parts(values, *size, shape.style.stroke_width), values, w, h)
                    self._finish_parts(shape, cell)
        return shape

    def _finish_parts(self, shape: ShapeElement, cell: ET.Element) -> None:
        """Give the parts of a shape its dashes and its hatching."""
        for part in shape.parts:
            part.dashed |= bool(shape.style.dash and part.stroke)
            color = shape.style.stroke if part.fill == SHAPE_STROKE else part.fill
            if color and part.fill not in (SHAPE_FILL, GLASS_FILL) and not part.gradient:
                part.pattern = self.style_extractor.extract_fill_pattern(cell.get("style", ""), color)

    def _add_label(
        self, shape: ShapeElement, cell: ET.Element, shape_type: str, values: Mapping[str, str], is_image: bool
    ) -> None:
        style_str = cell.get("style", "")
        font_color = self.style_extractor.extract_font_color(cell)
        paragraphs = self.text_reader.extract_text(cell.get("value", ""), font_color, style_str)
        if not paragraphs:
            return
        # A label of single words stays on one line, because PowerPoint would break within a long word
        word_wrap = self.style_extractor.extract_word_wrap(style_str) and any(
            _LINE_BREAK_RE.search("".join(run.text for run in paragraph.runs)) for paragraph in paragraphs
        )
        shape.label = build_label(
            paragraphs, shape_type, values, shape.w, shape.h, is_image, word_wrap,
            self.style_extractor.extract_label_background_color(cell),
        )
        self.text_reader.format_label(shape.label, cell)
        texts = self.text_reader.place_html(shape.label, cell, font_color)
        if not texts:
            shape.label = fit_label(shape.label, values)
            return
        if shape.label.inside and len(texts) == 1 and not texts[0].fill and not texts[0].border:
            # A single text stays in the shape
            text = texts[0]
            space = (text.y, text.x, shape.h - text.y - text.h, shape.w - text.x - text.w)
            text.insets = tuple(map(sum, zip(text.insets, space)))
            shape.label = place_images(replace(text, x=0.0, y=0.0, w=shape.w, h=shape.h, inside=True))
        else:
            # Texts of a drawing are mirrored with it, but labels are not
            for text in texts:
                if shape.transform.flip_h:
                    text.x = shape.w - text.x - text.w
                if shape.transform.flip_v:
                    text.y = shape.h - text.y - text.h
            shape.texts, shape.label = [*shape.texts, *texts], None

    @staticmethod
    def read_caption(shape: ShapeElement, outline: Outline) -> Optional[TextElement]:
        """The name that is part of a Kubernetes icon."""
        values = outline.style
        if outline.shape_type != "mxgraph.kubernetes.icon2" or values.get("kubernetesLabel") != "1" or not shape.parts:
            return None
        name = values.get("prIcon", "")
        size, y, lines = 0.2, 0.75, [name.replace("_", "-")]
        if name == "control_plane":
            size, y, lines = 0.12, 0.78, name.split("_")
        paragraphs = [TextParagraph([TextRun(
            line, DRAWIO_DEFAULT_FONT_FAMILY, font_size=size * min(shape.w, shape.h), font_color=shape.style.stroke,
        )]) for line in lines]
        w, h = estimate_text_size(paragraphs)
        return TextElement(
            x=shape.x + (shape.w - w) / 2, y=shape.y + shape.h * y - h / 2,
            label=Label(paragraphs, w=w, h=h, inside=False, word_wrap=False),
        )
