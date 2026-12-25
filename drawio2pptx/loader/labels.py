"""
Where the label of a shape goes, and how much space is around it.
"""
from typing import List, Mapping, Optional, Tuple

from ..data.shapes import shape_size, style_number
from ..model.intermediate import Label, TextParagraph

# Space (px) draw.io leaves around a label if the style has no "spacing", and what it adds at the top and bottom
_SPACING = 2.0
_EXTRA_TOP = 5.0
_EXTRA_BOTTOM = 1.0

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


def _get_margins(style: Mapping[str, str], align: str, vertical_align: Optional[str]) -> Insets:
    """Space that draw.io leaves around a label."""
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

    The label of swimlanes, tables, UML lifelines and UML frames is in their header, and
    boundedLbl=1 keeps labels off the lid of a cylinder, the wave of a document and the tab of a folder.
    """
    width, height, top, bottom, left = w, h, 0.0, 0.0, 0.0
    if shape_type in ("swimlane", "table", "tablerow"):
        header = shape_size(shape_type, style, "startSize")
        if style.get("horizontal", "1") == "0":
            width = header or width
        else:
            height = header or height
    elif shape_type == "umllifeline":
        height = shape_size(shape_type, style, "size")
    elif shape_type == "umlframe":
        width, height = shape_size(shape_type, style, "width"), shape_size(shape_type, style, "height")
    elif style.get("boundedLbl") == "1":
        if shape_type == "document":
            bottom = h * shape_size(shape_type, style, "size")
        elif shape_type == "cylinder3":
            top = shape_size(shape_type, style, "size") * (1 if style.get("lid") == "0" else 2)
            bottom = top * 0.15
        elif shape_type == "folder":
            # The defaults differ from the ones that draw.io draws the tab with
            tab_width, tab_height = style_number(style, "tabWidth", 15.0), style_number(style, "tabHeight", 15.0)
            if style.get("labelInHeader") == "1":
                width, height = tab_width, tab_height
                left = 0.0 if style.get("tabPosition") == "left" else max(w - width, 0.0)
            else:
                top = tab_height
    return (top, left, max(h - height, 0.0) + bottom, max(w - width, 0.0) - left)


def cylinder_lid(style: Mapping[str, str], h: float) -> float:
    """Height of the upper half of the lid of a cylinder."""
    return max(0.0, min(shape_size("cylinder3", style, "size"), h / 2))


def _get_preset_insets(shape_type: str, style: Mapping[str, str], h: float) -> Tuple[float, float]:
    """What the PowerPoint shape itself keeps free above and below its text."""
    if shape_type == "cylinder3":
        lid = cylinder_lid(style, h)
        return 2 * lid, lid
    if shape_type == "document":
        return 0.0, h * (1 - 17322 / 21600)
    return 0.0, 0.0


def build_label(
    paragraphs: List[TextParagraph], shape_type: str, style: Mapping[str, str], w: float, h: float,
    is_image: bool, word_wrap: bool, background: Optional[str],
) -> Label:
    """Place the text of a shape of the given size."""
    vertical_align = style.get("verticalAlign", "").lower() or None
    align = paragraphs[0].align
    side_x, side_y = get_label_side(style, is_image)
    label = Label(paragraphs, side_x * w, side_y * h, w, h, word_wrap=word_wrap, background=background)
    if (side_x, side_y) != (0, 0):
        # The label of an image goes right below it, even if the style centers it on the image
        if side_y > 0 and style.get("verticalLabelPosition", "").lower() != "bottom":
            vertical_align = "top"
        label.inside = False
        label.insets = _get_margins(style, align, vertical_align)
    else:
        margins = _get_margins(style, align, vertical_align)
        free = _get_title_insets(shape_type, style, w, h)
        own_top, own_bottom = _get_preset_insets(shape_type, style, h)
        label.insets = (
            margins[0] + free[0] - own_top, margins[1] + free[1], margins[2] + free[2] - own_bottom, margins[3] + free[3]
        )
        label.vertical = style.get("horizontal") == "0"
        label.shrink = style.get("overflow", "").lower() == "hidden"
        if label.shrink:
            label.insets = tuple(max(value, 0.0) for value in label.insets)
    label.vertical_align = vertical_align if vertical_align in ("top", "bottom") else "middle"
    return label
