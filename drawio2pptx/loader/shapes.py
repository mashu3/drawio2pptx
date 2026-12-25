"""
Turns the vertices of draw.io into shapes of the intermediate model.
"""
import re
from typing import Mapping, Optional, Tuple

from lxml import etree as ET

from ..data.shapes import shape_size, style_number
from ..fonts import DRAWIO_DEFAULT_FONT_FAMILY
from ..geom.perimeter import Outline, Rect
from ..model.intermediate import (
    Header, Label, Picture, ShapeElement, Style, TextElement, TextParagraph, TextRun, Transform,
)
from .geometry import get_absolute_position, parse_geometry
from .labels import build_label
from .resolver import ShapeResolver
from .style import StyleExtractor
from .text import TextReader, estimate_text_size

# Where a line may break: at white space, and next to any Chinese, Japanese or Korean character
_LINE_BREAK_RE = re.compile("[\\s\u3000-\u30ff\u3400-\u9fff\uac00-\ud7af\uf900-\ufaff\uff00-\uffef\U00020000-\U0003ffff]")

# Shapes that turn as a whole with "direction"
_ARROWS = ("right_arrow", "notched_right_arrow")


def normalize_image_path(image_path: str) -> str:
    """
    Return the URL of an image that belongs to draw.io (img/...), and any other path unchanged.

    Other paths can be local files. They must never be sent to a server, because they can
    contain names of users and folders.
    """
    relative_path = image_path.lstrip("/")
    if relative_path.startswith("img/") and not image_path.startswith("//"):
        return f"https://app.diagrams.net/{relative_path}"
    return image_path


def build_transform(style: Mapping[str, str], shape_type: str) -> Transform:
    """Rotation and mirroring of a shape. The direction of an arrow is part of its rotation."""
    rotation = style_number(style, "rotation", 0.0)
    flip_h, flip_v = style.get("flipH") == "1", style.get("flipV") == "1"
    turn = {"north": 270.0, "south": 90.0, "east": 0.0, "west": 180.0}.get(style.get("direction", "").lower())
    if shape_type in _ARROWS and turn is not None:
        # A mirrored arrow points the other way
        return Transform(rotation=(turn + 180.0 * (flip_h + flip_v)) % 360.0)
    return Transform(rotation=rotation, flip_h=flip_h, flip_v=flip_v)


def _place_icon(style: Mapping[str, str], w: float, h: float) -> Tuple[float, float, float, float]:
    """x, y, width and height of the image inside a box."""
    width, height = style_number(style, "imageWidth", 24.0), style_number(style, "imageHeight", 24.0)
    gap = style_number(style, "spacing", 2.0) + 5.0
    x = {"center": (w - width) / 2, "right": w - width - gap}.get(style.get("imageAlign", ""), gap)
    y = {"top": gap, "bottom": h - height - gap}.get(style.get("imageVerticalAlign", ""), (h - height) / 2)
    return (x, y, width, height)


class ShapeReader:
    """Reads vertices."""

    def __init__(self, style_extractor: StyleExtractor, text_reader: TextReader, resolver: ShapeResolver):
        self.style_extractor = style_extractor
        self.text_reader = text_reader
        self.resolver = resolver

    def read(self, cell: ET.Element, page: ET.Element) -> Optional[Tuple[Optional[ShapeElement], Outline]]:
        """
        Return the shape of a cell, and its outline for the connectors.

        The shape is None if it has no size, and the result is None if the cell has no geometry.
        """
        geometry = parse_geometry(cell)
        if geometry is None:
            return None
        _, _, w, h = geometry
        x, y = get_absolute_position(cell, geometry[0], geometry[1], page)
        shape_type = self.style_extractor.extract_shape_type(cell)
        values = self.style_extractor.extract_style_values(cell.get("style", ""))
        outline = Outline(Rect(x, y, w, h), shape_type, values)
        shape = self._build_shape(cell, page, outline) if w > 0 and h > 0 else None
        return shape, outline

    def _build_shape(self, cell: ET.Element, page: ET.Element, outline: Outline) -> ShapeElement:
        (x, y, w, h), shape_type, values = outline.area, outline.shape_type, outline.style
        shape = ShapeElement(
            id=cell.get("id"), link=cell.get("link"), x=x, y=y, w=w, h=h,
            transform=build_transform(values, shape_type), style=self._build_style(cell, page),
        )
        image = values.get("image")
        # Only shape=image is an image. Any other box keeps its look and shows a small icon
        is_image = bool(image) and shape_type not in ("rectangle", "label")
        if image:
            shape.picture = Picture(
                normalize_image_path(image), *((0.0, 0.0, w, h) if is_image else _place_icon(values, w, h)),
                stretch=not is_image or values.get("imageAspect") == "0",
                opacity=self.style_extractor.extract_opacity(cell.get("style", ""))["all"],
            )
        if is_image:
            shape.style.fill = shape.style.stroke = None
        else:
            resolved = self.resolver.resolve(shape.id, shape_type, values, w, h)
            shape.preset, shape.adjustments, shape.parts = resolved.preset, resolved.adjustments, resolved.parts
        if shape.preset == "rect" and not shape.parts and values.get("rounded") == "1":
            shape.preset = "roundRect"

        self._add_label(shape, cell, shape_type, values, is_image)
        if shape_type == "swimlane":
            size = shape_size(shape_type, values, "startSize")
            if size > 0:
                shape.header = Header(
                    size=size,
                    horizontal=values.get("horizontal", "1") == "1",
                    line=values.get("swimlaneLine") != "0",
                    body_fill=self.style_extractor.extract_swimlane_fill_color(cell),
                )
        self._fit_frame(shape, shape_type, values)
        return shape

    def _build_style(self, cell: ET.Element, page: ET.Element) -> Style:
        extractor, style_str = self.style_extractor, cell.get("style", "")
        no_stroke = extractor.is_text_style(style_str) or extractor.extract_no_stroke(cell)
        opacity = extractor.extract_opacity(style_str)
        return Style(
            fill=extractor.extract_fill_color(cell),
            gradient_color=extractor.extract_gradient_color(cell),
            gradient_direction=extractor.extract_gradient_direction(cell),
            stroke=None if no_stroke else extractor.extract_stroke_color(cell),
            stroke_width=extractor.extract_style_float(style_str, "strokeWidth", 1.0),
            dash=extractor.extract_dash(style_str),
            fill_opacity=opacity["fill"],
            stroke_opacity=opacity["stroke"],
            has_shadow=extractor.extract_shadow(cell, page),
        )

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

    @staticmethod
    def _fit_frame(shape: ShapeElement, shape_type: str, values: Mapping[str, str]) -> None:
        """Adapt the frame of shapes for which PowerPoint uses it in another way than draw.io."""
        x, y, w, h = shape.x, shape.y, shape.w, shape.h
        if shape_type == "step" and "size" in values:
            # Leave a gap to the next step
            shape.w = max(w - max(0.0, min(style_number(values, "size", 0.0) * 0.1, w * 0.3)), 1.0)
        elif shape_type in _ARROWS and values.get("direction", "").lower() in ("north", "south"):
            # draw.io gives the frame of the turned arrow, and PowerPoint needs the one before turning it
            shape.x, shape.y = x + (w - h) / 2, y + (h - w) / 2
            shape.w, shape.h = h, w
        else:
            return
        if shape.label and shape.label.inside:
            shape.label.w, shape.label.h = shape.w, shape.h
        elif shape.label:
            shape.label.x += x - shape.x
            shape.label.y += y - shape.y
