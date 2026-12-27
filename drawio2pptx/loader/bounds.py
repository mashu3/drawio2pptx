"""
Fits the elements of a page on its slide.
"""
import math
from typing import List, Optional, Tuple

from ..config import DEFAULT_SLIDE_SIZE_PX, SLIDE_MARGIN_PX
from ..geom.perimeter import rotate
from ..model.intermediate import ConnectorElement, Element, GroupElement, Page, ShapeElement, TableElement, TextElement
from .labels import find_text
from .text import estimate_text_size

Bounds = Tuple[float, float, float, float]  # left, top, right, bottom


def _get_shape_bounds(shape: ShapeElement) -> Bounds:
    center_x, center_y, w, h = shape.x + shape.w / 2, shape.y + shape.h / 2, shape.w, shape.h
    if shape.transform.rotation % 180 == 90:
        w, h = h, w
    x0, y0, x1, y1 = center_x - w / 2, center_y - h / 2, center_x + w / 2, center_y + h / 2
    label = shape.label

    def include(x: float, y: float, width: float, height: float) -> Bounds:
        """The bounds with a text of this size around a point. It turns with the shape."""
        xs, ys = zip(*(
            rotate(corner, shape.transform.rotation, (center_x, center_y))
            for corner in ((x + i * width / 2, y + j * height / 2) for i in (-1, 1) for j in (-1, 1))
        ))
        return (min(x0, *xs), min(y0, *ys), max(x1, *xs), max(y1, *ys))

    if label and label.inside and not label.word_wrap and not label.shrink:
        # It can be longer than the shape
        x, y, width, height = find_text(label)
        return include(shape.x + x + width / 2, shape.y + y + height / 2, width, height)
    if label and not label.inside:
        # Include the label. It is next to the shape and can be larger than it.
        width, height = estimate_text_size(label.paragraphs)
        if label.word_wrap:
            width = label.h if label.vertical else label.w
        if label.vertical:
            width, height = height, width

        def place(distance: float, box: float, text: float) -> float:
            """How far the center of the text is from the center of the shape."""
            return 0.0 if abs(distance) < 1e-6 else (box + text) / 2 * (1 if distance > 0 else -1)

        label_x = center_x + place(shape.x + label.x + label.w / 2 - center_x, label.w, width)
        label_y = center_y + place(shape.y + label.y + label.h / 2 - center_y, label.h, height)
        return include(label_x, label_y, width, height)
    return (x0, y0, x1, y1)


def _get_text_bounds(text: TextElement) -> Bounds:
    label, turn = text.label, math.radians(text.rotation)
    if not turn:
        return (text.x, text.y, text.x + label.w, text.y + label.h)
    cos, sin = math.cos(turn), math.sin(turn)
    corners = [(x, y) for x in (label.x, label.x + label.w) for y in (label.y, label.y + label.h)]
    xs, ys = zip(*((text.x + x * cos - y * sin, text.y + x * sin + y * cos) for x, y in corners))
    return (min(xs), min(ys), max(xs), max(ys))


def _get_bounds(elements: List[Element]) -> Optional[Bounds]:
    """The area that the elements take up, or None if there are none."""
    boxes: List[Bounds] = []
    for element in elements:
        if isinstance(element, ShapeElement):
            boxes.append(_get_shape_bounds(element))
        elif isinstance(element, GroupElement):
            boxes += filter(None, [_get_bounds(element.elements)])
        elif isinstance(element, ConnectorElement):
            xs, ys = zip(*element.points)
            boxes.append((min(xs), min(ys), max(xs), max(ys)))
        elif isinstance(element, TableElement):
            boxes.append((element.x, element.y, element.x + sum(element.columns), element.y + sum(element.rows)))
        else:
            boxes.append(_get_text_bounds(element))
    if not boxes:
        return None
    left, top, right, bottom = zip(*boxes)
    return (min(left), min(top), max(right), max(bottom))


def _get_offset(low: float, high: float, page: float, off_page: bool) -> float:
    if not off_page and low >= -1:
        return 0.0
    if high - low > page:
        return SLIDE_MARGIN_PX - low  # the slide grows
    return (page - (high - low)) / 2 - low if off_page else -low


def _move(elements: List[Element], dx: float, dy: float) -> None:
    for element in elements:
        if isinstance(element, ConnectorElement):
            for path in filter(None, (element, element.jumps)):
                path.points = [(x + dx, y + dy) for x, y in path.points]
        elif isinstance(element, GroupElement):
            _move(element.elements, dx, dy)
        else:
            element.x += dx
            element.y += dy


def fit_page(page: Page) -> None:
    """
    Move a diagram that is off its page, or continues past the left or top edge, and enlarge the
    page if the diagram is larger.
    """
    bounds = _get_bounds(page.elements)
    if bounds is None:
        return
    has_size = bool(page.width and page.height)
    width, height = (page.width, page.height) if has_size else DEFAULT_SLIDE_SIZE_PX
    left, top, right, bottom = bounds
    off_page = right < 0 or bottom < 0 or left > width or top > height
    dx, dy = _get_offset(left, right, width, off_page), _get_offset(top, bottom, height, off_page)
    if dx or dy:
        _move(page.elements, dx, dy)

    # Lines and rounding may touch the edge
    fits_x, fits_y = right + dx <= width + 1, bottom + dy <= height + 1
    if not (fits_x and fits_y):
        page.width = width if fits_x else right + dx + SLIDE_MARGIN_PX
        page.height = height if fits_y else bottom + dy + SLIDE_MARGIN_PX
