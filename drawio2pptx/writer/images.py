"""
Adds images to slides.
"""
import io
import math
from typing import Optional, Tuple

from lxml import etree as ET

from ..config import ConversionConfig
from ..geom.units import EMU_PER_PX, px_to_emu
from ..media.image_utils import prepare_image_for_pptx
from ..model.intermediate import ShapeElement
from .xml import a


def rotate_with(x: float, y: float, w: float, h: float, area_w: float, area_h: float, angle: float) -> Tuple[float, float]:
    """The new position of a box that turns around the center of an area (degrees, clockwise)."""
    turn = math.radians(angle)
    dx, dy = x + w / 2 - area_w / 2, y + h / 2 - area_h / 2
    return (
        area_w / 2 + dx * math.cos(turn) - dy * math.sin(turn) - w / 2,
        area_h / 2 + dx * math.sin(turn) + dy * math.cos(turn) - h / 2,
    )


def add_image(shapes, shape: ShapeElement, config: ConversionConfig):
    """Add the picture of a shape. Returns None if the image cannot be loaded."""
    picture = shape.picture
    flip_h, flip_v = shape.transform.flip_h, shape.transform.flip_v
    x = shape.w - picture.x - picture.w if flip_h else picture.x
    y = shape.h - picture.y - picture.h if flip_v else picture.y
    if shape.transform.rotation:
        x, y = rotate_with(x, y, picture.w, picture.h, shape.w, shape.h, shape.transform.rotation)
    left, top = px_to_emu(shape.x + x), px_to_emu(shape.y + y)
    width, height = px_to_emu(picture.w), px_to_emu(picture.h)
    embedded = picture.source.startswith("data:")
    content, image_width, image_height, _ = prepare_image_for_pptx(
        data_uri=picture.source if embedded else None,
        file_path=None if embedded else picture.source,
        target_width_px=_whole_px(width),
        target_height_px=_whole_px(height),
        config=config,
    )
    if not content:
        return None

    if image_width and image_height and not picture.stretch:
        scale = min(width / image_width, height / image_height)
        fitted_width, fitted_height = round(image_width * scale), round(image_height * scale)
        left += (width - fitted_width) // 2
        top += (height - fitted_height) // 2
        width, height = fitted_width, fitted_height

    result = shapes.add_picture(io.BytesIO(content), left, top, width, height)
    if picture.opacity < 1:
        ET.SubElement(result._element.find(f".//{a('blip')}"), a("alphaModFix"), amt=str(round(picture.opacity * 100000)))
    result.line.fill.background()
    for name, is_set in (("flipH", flip_h), ("flipV", flip_v)):
        if is_set:
            result._element.spPr.find(a("xfrm")).set(name, "1")
    if shape.transform.rotation:
        result.rotation = shape.transform.rotation
    return result


def _whole_px(emu: int) -> Optional[int]:
    return int(emu / EMU_PER_PX) if emu else None
