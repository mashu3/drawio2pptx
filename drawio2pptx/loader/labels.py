"""
Where the label of a shape goes, and how much space is around it.
"""
import math
from dataclasses import replace
from typing import List, Mapping, Optional, Tuple

from ..data.shapes import shape_size, style_number
from ..fonts import DRAWIO_DEFAULT_FONT_FAMILY
from ..model.intermediate import Label, TextParagraph
from ..numbers import parse_number
from ..stencil.basic import label_insets
from .label_images import longest_word, measure_text, place_images

# Space (px) draw.io leaves around a label if the style has no "spacing", and what it adds at the top and bottom
_SPACING = 2.0
_EXTRA_TOP = 5.0
_EXTRA_BOTTOM = 1.0

# How small (%) text that does not fit gets at most. This is the limit of PowerPoint
_LEAST_SCALE = 25
# Which part of the width to use for it, as lines of PowerPoint may be a little longer
_SURE_WIDTH = 0.95

# Fonts whose width is known
_MEASURED_FONTS = {"helvetica", "arial", "courier new", "courier"}

Insets = Tuple[float, float, float, float]  # top, left, bottom, right


def get_label_side(style: Mapping[str, str], is_image: bool) -> Tuple[int, int]:
    """
    Where the label is: (-1, 0) left, (1, 0) right, (0, -1) above, (0, 1) below, (0, 0) inside.

    A label next to the shape gets an area as large as the shape itself, on that side.
    """
    side = (
        {"left": -1, "right": 1}.get(style.get("labelPosition", "").lower(), 0),
        {"top": -1, "bottom": 1}.get(style.get("verticalLabelPosition", "").lower(), 0),
    )
    # Text on top of an image would be hard to read
    return (0, 1) if is_image and side == (0, 0) else side


def get_margins(style: Mapping[str, str], align: str, vertical_align: Optional[str]) -> Insets:
    """Space that draw.io leaves around a label. It turns with the text."""
    top, left, bottom, right = _get_margins(style, align, vertical_align)
    return (right, top, left, bottom) if style.get("horizontal") == "0" else (top, left, bottom, right)


def _get_margins(style: Mapping[str, str], align: str, vertical_align: Optional[str]) -> Insets:
    """The space around a label that is not turned."""
    if style.get("overflow") in ("fill", "width"):
        return (0.0, 0.0, 0.0, 0.0)
    spacing = style_number(style, "spacing", _SPACING)
    top, left, bottom, right = (
        style_number(style, f"spacing{name}", 0.0) for name in ("Top", "Left", "Bottom", "Right")
    )
    # Text may be a little wider in PowerPoint. Use the default space, except on the side the
    # text is aligned to, so that lines do not wrap earlier than in draw.io.
    reserve = max(spacing - _SPACING, 0.0)
    return (
        spacing + top + (_EXTRA_TOP if vertical_align == "top" else 0.0),
        (spacing if align == "left" else reserve) + left,
        spacing + bottom + (_EXTRA_BOTTOM if vertical_align == "bottom" else 0.0),
        (spacing if align == "right" else reserve) + right,
    )


def _get_title_insets(shape_type: str, style: Mapping[str, str], w: float, h: float) -> Insets:
    """
    What to leave free besides the title of a shape.

    The label of swimlanes and tables is in their header. shapes.json has the insets of other shapes.
    """
    has_header = shape_type in ("swimlane", "table", "tablerow")
    if has_header and "1" in (style.get("flipH"), style.get("flipV")):
        # The header is mirrored, but not its text
        inner = {key: value for key, value in style.items() if key not in ("flipH", "flipV")}
        top, left, bottom, right = _get_title_insets(shape_type, inner, w, h)
        if style.get("flipH") == "1":
            left, right = right, left
        if style.get("flipV") == "1":
            top, bottom = bottom, top
        return (top, left, bottom, right)
    if shape_type in ("swimlane", "table") and style.get("direction") in ("north", "south", "west"):
        # The header is turned, but not its text
        direction = style["direction"]
        inner = {key: value for key, value in style.items() if key != "direction"}
        size = (w, h) if direction == "west" else (h, w)
        top, left, bottom, right = _get_title_insets(shape_type, inner, *size)
        return {
            "south": (left, bottom, right, top), "west": (bottom, right, top, left), "north": (right, top, left, bottom),
        }[direction]
    width, height = w, h
    if has_header:
        header = shape_size(shape_type, style, "startSize")
        if header <= 0:
            # Without a header, the label of a swimlane is on its edge, and the one of a table in the middle
            header = 0.0 if shape_type == "swimlane" and style.get("fixedHeader") != "0" else math.inf
        if style.get("horizontal", "1") == "0":
            width = header
        else:
            height = header
    elif shape_type in ("rectangle", "label"):
        return (0.0, 0.0, min(max(style_number(style, "footerSize", 0.0), 0.0), h), 0.0)
    else:
        return label_insets(shape_type, style, w, h)
    return (0.0, 0.0, max(h - height, 0.0), max(w - width, 0.0))


def cylinder_lid(shape_type: str, style: Mapping[str, str], h: float) -> float:
    """Height of the upper half of the lid of a cylinder."""
    size = shape_size("cylinder3", style, "size") if shape_type == "cylinder3" else min(40.0, h / 5)
    return max(0.0, min(size, h / 2))


def estimate_size(paragraphs: List[TextParagraph]) -> Tuple[float, float]:
    """The size (px) of a text that does not wrap, rather too large than too small."""
    width, height = measure_text(paragraphs)
    fonts = {(run.font_family or DRAWIO_DEFAULT_FONT_FAMILY).lower() for item in paragraphs for run in item.runs}
    return width * (1.01 if fonts <= _MEASURED_FONTS else 1.2) + 1.0, height


def _narrow(label: Label, align: str, can_grow: bool = False) -> None:
    """
    Make the box as wide as its text, but only wider than it was if it can grow. Within it, single
    paragraphs can be aligned in another way than the whole text, which stays at its place.
    """
    top, left, bottom, right = label.insets
    free = label.w - left - right - estimate_size(label.paragraphs)[0] * label.scale
    if not can_grow:
        free = max(free, 0.0)
    share = {"left": 0.0, "right": 1.0}.get(align, 0.5)
    label.insets = (top, left + free * share, bottom, right + free * (1 - share))


def _detach(label: Label, align: str) -> None:
    """Give a label a box of its own that is as large as its text, so that a line can be drawn around it."""
    top, left, bottom, right = label.insets
    space = max(label.w - left - right, 1.0) / label.scale if label.word_wrap else math.inf
    height = measure_text(label.paragraphs, space)[1] * label.scale
    if label.shrink:
        height = min(height, max(label.h, 1.0))
    _narrow(label, align, can_grow=not label.word_wrap and not label.shrink)
    left, right = label.insets[1], label.insets[3]
    share = {"top": 0.0, "bottom": 1.0}.get(label.vertical_align, 0.5)
    label.x, label.y = label.x + left, label.y + top + (label.h - top - bottom - height) * share
    label.w, label.h = max(label.w - left - right, 1.0), height
    label.insets, label.inside = (0.0, 0.0, 0.0, 0.0), False
    label.fill, label.background = label.background, None


def _get_padding(style: Mapping[str, str]) -> Insets:
    """labelPadding, the space between a text and the edge of its background. One to four numbers, as in CSS."""
    values = [max(parse_number(text) or 0.0, 0.0) for text in style.get("labelPadding", "").split()[:4]] or [0.0]
    top, right = values[0], values[1] if len(values) > 1 else values[0]
    return (
        top, values[3] if len(values) > 3 else right, values[2] if len(values) > 2 else top, right,
    )


def pad_label(label: Label, style: Mapping[str, str]) -> Label:
    """Make the background of a text that has a box of its own larger than the text, which stays at its place."""
    padding = _get_padding(style)
    if not any(padding) or not (label.fill or label.background or label.border):
        return label
    top, left, bottom, right = padding
    return place_images(replace(
        label, x=label.x - left, y=label.y - top, w=label.w + left + right, h=label.h + top + bottom, insets=padding,
        fill=label.fill or label.background, background=None,
    ))


def fit_table_cell(label: Label, x: float, y: float, w: float, h: float) -> Optional[Label]:
    """
    Return the label for a cell of a table, or None if it does not fit. PowerPoint always breaks lines in
    tables, and makes rows higher if they are too low for their text.

    Args:
        x, y, w, h: Position in the shape that the label belongs to, and size of the cell
    """
    top, left, bottom, right = label.insets
    top, left = max(top - y, 0.0), max(left - x, 0.0)
    bottom, right = max(bottom - (label.h - y - h), 0.0), max(right - (label.w - x - w), 0.0)
    is_upright = label.vertical or label.direction.startswith("vertical")
    space = h if is_upright else w - left - right
    length, thickness = 0.0, 0.0
    for paragraph in label.paragraphs:
        width, height = estimate_size([paragraph])
        lines = math.ceil(max(width - 4.0, 1.0) / space) if space > 0 else 2
        if lines > 1 and (is_upright or not label.word_wrap):
            return None
        length, thickness = max(length, width - 4.0), thickness + height * lines
    free = h - (length if is_upright else thickness)
    if free < 0 or is_upright and thickness > w:
        return None
    scale = min(free / (top + bottom), 1.0) if top + bottom > 0 else 1.0
    insets = (top * scale, left, bottom * scale, right)
    return place_images(replace(label, x=0.0, y=0.0, w=w, h=h, scale=1.0, insets=insets))


def build_label(
    paragraphs: List[TextParagraph], shape_type: str, style: Mapping[str, str], w: float, h: float,
    is_image: bool, word_wrap: bool, background: Optional[str],
) -> Label:
    """Place the text of a shape of the given size."""
    vertical_align = style.get("verticalAlign", "").lower() or None
    align = style.get("align", "").lower()
    align = align if align in ("left", "right") else "center"
    if style.get("overflow") == "fill" and (style.get("html") == "1" or style.get("whiteSpace") == "wrap"):
        vertical_align = "top"  # HTML that fills the shape starts at its top
    side_x, side_y = get_label_side(style, is_image)
    label = Label(paragraphs, side_x * w, side_y * h, w, h, word_wrap=word_wrap, background=background)
    label.vertical = style.get("horizontal") == "0"
    if (side_x, side_y) != (0, 0):
        # The label of an image goes right below it, even if the style centers it on the image
        if side_y > 0 and style.get("verticalLabelPosition", "").lower() != "bottom":
            vertical_align = "top"
        label.inside = False
        label.insets = get_margins(style, align, vertical_align)
        if label.vertical and side_y:
            label.y = -label.y  # draw.io turns the text around the shape, but only up and down
    else:
        margins = get_margins(style, align, vertical_align)
        free = _get_title_insets(shape_type, style, w, h)
        label.insets = tuple(margin + space for margin, space in zip(margins, free))
        label.shrink = style.get("overflow", "").lower() == "hidden"
    label.vertical_align = vertical_align if vertical_align in ("top", "bottom") else "middle"
    return label


def shrink_to_text(label: Label, align: str, size: Tuple[float, float]) -> Label:
    """Return a label whose box is as large as its text and at the same place, even if there was no space for it."""
    top, left, bottom, right = label.insets
    w, h = label.w - left - right if label.word_wrap else size[0], size[1]
    x_share = {"left": 0.0, "right": 1.0}.get(align, 0.5)
    y_share = {"top": 0.0, "bottom": 1.0}.get(label.vertical_align, 0.5)
    return place_images(replace(
        label, x=label.x + left + (label.w - left - right - w) * x_share,
        y=label.y + top + (label.h - top - bottom - h) * y_share, w=w, h=h, insets=(0.0, 0.0, 0.0, 0.0),
    ))


def find_text(label: Label) -> Tuple[float, float, float, float]:
    """x, y, width and height of the text of a label, from the shape that it is in. Measured with some reserve."""
    top, left, bottom, right = label.insets
    space_x, space_y = label.w - left - right, label.h - top - bottom
    if label.direction.startswith("vertical"):
        shares, size = (0.5, 0.5), (space_x, space_y)
    else:
        aligns = {paragraph.align for paragraph in label.paragraphs}
        is_mixed = len(aligns) > 1
        along = 0.5 if is_mixed else {"left": 0.0, "right": 1.0}.get(aligns.pop(), 0.5)
        across = {"top": 0.0, "bottom": 1.0}.get(label.vertical_align, 0.5)
        length = space_y if label.vertical else space_x
        text_w = estimate_size(label.paragraphs)[0] * label.scale
        if label.word_wrap:
            text_w = min(text_w, max(length, 1.0))
        elif is_mixed:
            text_w = max(text_w, length)
        text_h = measure_text(label.paragraphs, max(length, 1.0) / label.scale if label.word_wrap else math.inf)[1]
        size, shares = (text_w, text_h * label.scale), (along, across)
        if label.vertical:
            size, shares = size[::-1], (across, 1.0 - along)  # Its lines start at the bottom
    return (
        label.x + left + (space_x - size[0]) * shares[0], label.y + top + (space_y - size[1]) * shares[1], *size,
    )


def is_text_within(label: Label, x: float, y: float, w: float, h: float) -> bool:
    """Whether an area of a shape has some of the text of its label."""
    text_x, text_y, text_w, text_h = find_text(label)
    return text_x < x + w and x < text_x + text_w and text_y < y + h and y < text_y + text_h


def _keep_margins(label: Label) -> None:
    """PowerPoint ignores the margins above the first line and below the last one, so add them to the insets."""
    if not label.paragraphs or label.direction.startswith("vertical"):
        return
    above, below = label.paragraphs[0].space_before_pt / 0.75, (label.paragraphs[-1].space_after_pt or 0.0) / 0.75
    if label.vertical_align == "middle":
        above, below = max(above - below, 0.0), max(below - above, 0.0)  # Which leaves the text at the same place
    elif label.vertical_align == "top":
        below = 0.0
    else:
        above = 0.0
    top, left, bottom, right = label.insets
    if label.vertical:
        label.insets = (top, left + above, bottom, right + below)
    else:
        label.insets = (top + above, left, bottom + below, right)


def _shrink(label: Label) -> None:
    """Make a text so small that nothing of it sticks out of its shape. Text in one line gets more if that helps."""
    top, left, bottom, right = label.insets
    w, h = label.w - left - right, label.h - top - bottom
    if label.vertical or label.direction.startswith("vertical"):
        w, h = h, w
    if min(w, h) <= 0 or any(run.image for paragraph in label.paragraphs for run in paragraph.runs):
        return
    # draw.io shows most of a line of which less than half is cut off
    line = measure_text(label.paragraphs[-1:])[1]
    word = 0.0 if label.word_wrap else longest_word(label.paragraphs)
    for percent in range(100, _LEAST_SCALE - 1, -5):
        label.scale = percent / 100
        space = (w if percent == 100 else w * _SURE_WIDTH) / label.scale
        for wraps in (True,) if label.word_wrap else (False, True):
            width, height = measure_text(label.paragraphs, space if wraps else math.inf)
            # The space around the text may be used, too
            fits = word <= space if wraps else width * label.scale <= w + 2 * _SPACING
            rest = line / 2 if percent == 100 and wraps == label.word_wrap else 0.0
            if fits and height * label.scale <= h + 2 * _SPACING + rest:
                label.word_wrap = wraps
                return


def fit_label(label: Label, style: Mapping[str, str]) -> Label:
    """Adjust a label whose format is complete to how PowerPoint aligns text."""
    _keep_margins(label)
    if label.shrink:
        _shrink(label)
    if label.vertical or style.get("overflow") in ("fill", "width"):
        return place_images(label)
    align = style.get("align", "").lower()
    align = align if align in ("left", "right") else "center"
    if label.direction.startswith("vertical"):
        # Lines run downwards, so what is on the left or right depends on the side they start from
        starts = "right" if label.direction == "vertical-rl" else "left"
        along = {"top": "left", "bottom": "right"}.get(label.vertical_align, "center")
        for paragraph in label.paragraphs:
            paragraph.align = along if paragraph.align == align else paragraph.align
        label.vertical_align = "middle" if align == "center" else "top" if align == starts else "bottom"
    elif label.border or label.background and any(_get_padding(style)):
        _detach(label, align)
        return pad_label(place_images(label), style)
    elif any(paragraph.align != align for paragraph in label.paragraphs):
        _narrow(label, align)
    return place_images(label)
