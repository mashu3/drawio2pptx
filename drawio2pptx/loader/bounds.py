"""
Fits the elements of a page on its slide.
"""
import math
from typing import List, Optional, Tuple

from ..config import DEFAULT_SLIDE_SIZE_PX, SLIDE_MARGIN_PX
from ..geom.perimeter import rotate
from ..model.intermediate import ConnectorElement, Element, GroupElement, Page, ShapeElement, TableElement, TextElement
from .labels import find_text

Bounds = Tuple[float, float, float, float]  # left, top, right, bottom


def _get_shape_bounds(shape: ShapeElement) -> Bounds:
    """The area of a shape with its texts and their images, which can be larger than the shape."""
    boxes = [(0.0, 0.0, shape.w, shape.h)]
    for label in filter(None, [shape.label, *shape.texts]):
        if label.inside and label.shrink:
            continue
        boxes.append(find_text(label) if label.paragraphs else (label.x, label.y, label.w, label.h))
        for image in (run.image for paragraph in label.paragraphs for run in paragraph.runs if run.image):
            w, h = (image.h, image.w) if label.vertical else (image.w, image.h)
            x, y = image.x + (image.w - w) / 2, image.y + (image.h - h) / 2
            boxes.append((label.x + x, label.y + y, w, h))
    center = shape.x + shape.w / 2, shape.y + shape.h / 2
    xs, ys = zip(*(
        rotate((shape.x + corner_x, shape.y + corner_y), shape.transform.rotation, center)
        for x, y, w, h in boxes for corner_x in (x, x + w) for corner_y in (y, y + h)
    ))
    return (min(xs), min(ys), max(xs), max(ys))


def _get_text_bounds(text: TextElement) -> Bounds:
    label, turn = text.label, math.radians(text.rotation)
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
