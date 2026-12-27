"""
Adds what shapes and connectors can have besides their own drawing: copies behind them, and a badge with a number.
"""
from dataclasses import replace
from typing import Callable, Dict, List, Mapping, Sequence, Tuple
from urllib.parse import unquote

from lxml import etree as ET

from ..data.shapes import style_number
from ..fonts import DRAWIO_DEFAULT_FONT_FAMILY
from ..geom.polyline import label_point
from ..model.intermediate import Element, Label, ShapeElement, TableElement, TextElement, TextParagraph, TextRun
from .labels import estimate_size

Item = Tuple[ET._Element, List[Element]]

_MAX_COPIES = 10
_BADGE_PADDING = 3.0  # With its border
_BADGE_OFFSET = 4.0  # How far it reaches into its shape


def _make_copies(shape: ShapeElement, style: Mapping[str, str]) -> List[Element]:
    """The copies behind a shape, from back to front. They have no text."""
    if style.get("multiple") != "1" or not (shape.style.fill or shape.style.stroke or shape.parts or shape.picture):
        return []
    dx, dy = style_number(style, "multipleDx", 8.0), style_number(style, "multipleDy", -8.0)
    count = min(int(style_number(style, "multipleCount", 2.0)), _MAX_COPIES)
    copies = [
        replace(
            shape, id=f"{shape.id}-copy-{index}", link=None, description=None, label=None, texts=[],
            x=shape.x + index * dx, y=shape.y + index * dy, style=replace(shape.style, shadow=None),
        )
        for index in range(count, 0, -1)
    ]
    if copies:  # There is one shadow behind all of them
        copies[0].style, shape.style = shape.style, copies[0].style
    return copies


def _make_badge(text: str, x: float, y: float, rotation: float) -> TextElement:
    """A text in a yellow box whose lower left corner is at this point. It turns around this corner."""
    paragraphs = [TextParagraph([TextRun(text, DRAWIO_DEFAULT_FONT_FAMILY, 12.0)])]
    w, h = (size + 2 * _BADGE_PADDING for size in estimate_size(paragraphs))
    return TextElement(x=x, y=y, rotation=rotation, label=Label(
        paragraphs, y=-h, w=w, h=h, inside=False, insets=(_BADGE_PADDING,) * 4, word_wrap=False, fill="FFFF00", border="808080",
    ))


def decorate(
    items: List[Item], read_style: Callable[[str], Mapping[str, str]],
    lines: Dict[ET._Element, Tuple[Mapping[str, str], Sequence[Tuple[float, float]]]],
) -> List[Item]:
    """
    Return the cells of a page together with their copies and badges.

    Args:
        items: The cells that are drawn, from back to front, and what is drawn for them
        lines: The style and path of the connectors
    """
    result, number = [], 0
    for cell, elements in items:
        style, first = read_style(cell.get("style", "")), elements[0]
        if isinstance(first, ShapeElement) and cell not in lines:
            elements = [*_make_copies(first, style), *elements]
        if style.get("enumerate") == "1":
            text = unquote(style.get("enumerateValue", ""))
            if not text:
                number += 1
                text = str(number)
            if cell in lines:
                x, y = label_point(lines[cell][1], 0.0, 0.0)
            else:
                width = sum(first.columns) if isinstance(first, TableElement) else first.w
                x, y = first.x + width - _BADGE_OFFSET, first.y + _BADGE_OFFSET
            # Like the text of the shape
            rotation = style_number(style, "rotation", 0.0) - (90 if style.get("horizontal", "1") == "0" else 0)
            elements = [*elements, _make_badge(text, x, y, rotation % 360)]
        result.append((cell, elements))
    return result
