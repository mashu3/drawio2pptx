"""
Adds images to slides.
"""
import io
import math
from typing import Optional, Tuple

from lxml import etree as ET

from ..config import ConversionConfig
from ..geom.units import EMU_PER_PX, MAX_EMU, px_to_emu
from ..media.image_utils import prepare_image_for_pptx
from ..model.intermediate import InlineImage, ShapeElement
from .vector_shape import clip_to
from .xml import a, add_shadow

_MAX_CUT_SIZE = 4096  # Of images that are drawn for a slide, of which only a part is visible (px)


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
    picture_width, picture_height = picture.w, picture.h
    if picture.rotation % 180:
        # It is turned around its center, together with how it is mirrored
        picture_width, picture_height = picture.h, picture.w
        x, y = x + (picture.w - picture.h) / 2, y + (picture.h - picture.w) / 2
        flip_h, flip_v = flip_v, flip_h
    left, top = px_to_emu(shape.x + x), px_to_emu(shape.y + y)
    width, height = px_to_emu(picture_width), px_to_emu(picture_height)
    is_cut = any(picture.crop) or bool(picture.clip)
    # The size of the whole image, of which the shape shows a part
    crop_left, crop_top, crop_right, crop_bottom = picture.crop
    full_width, full_height = width / (1 - crop_left - crop_right), height / (1 - crop_top - crop_bottom)
    # Only icons in shapes keep the aspect ratio of their size and are stretched together with it
    fills_area = not picture.stretch or isinstance(picture, InlineImage)
    detail = min(1.0, _MAX_CUT_SIZE * EMU_PER_PX / max(full_width, full_height, 1)) if is_cut else 1.0
    embedded = picture.source.startswith("data:")
    content, image_width, image_height, is_svg = prepare_image_for_pptx(
        data_uri=picture.source if embedded else None,
        file_path=None if embedded else picture.source,
        target_width_px=_whole_px(full_width * detail),
        target_height_px=_whole_px(full_height * detail),
        config=config,
        fills_area=fills_area,
    )
    if not content:
        return None
    is_fitted = bool(image_width and image_height) and not picture.stretch and not is_svg

    margins = 0.0, 0.0
    if is_cut:
        if is_fitted:
            scale = min(full_width / image_width, full_height / image_height)
            margins = (full_width - image_width * scale) / 2, (full_height - image_height * scale) / 2
    elif is_fitted:
        scale = min(width / image_width, height / image_height)
        fitted_width, fitted_height = round(image_width * scale), round(image_height * scale)
        left = min(left + (width - fitted_width) // 2, MAX_EMU)
        top = min(top + (height - fitted_height) // 2, MAX_EMU)
        width, height = fitted_width, fitted_height

    result = shapes.add_picture(io.BytesIO(content), left, top, width, height)
    if is_cut:
        # What is cut off, as shares of the image without its margins. It is negative where they are visible
        cuts = [
            round((share * full - margin) / (full - 2 * margin) * 100000)
            for share, full, margin in zip(picture.crop, (full_width, full_height) * 2, margins * 2)
        ]
        if any(cuts):
            source = ET.Element(a("srcRect"), {side: str(cut) for side, cut in zip("ltrb", cuts) if cut})
            result._element.find(f".//{a('blip')}").addnext(source)
        if picture.clip:
            clip_to(result._element.spPr, picture.clip, picture_width, picture_height)
    if picture.opacity < 1:
        ET.SubElement(result._element.find(f".//{a('blip')}"), a("alphaModFix"), amt=str(round(picture.opacity * 100000)))
    result.line.fill.background()
    for name, is_set in (("flipH", flip_h), ("flipV", flip_v)):
        if is_set:
            result._element.spPr.find(a("xfrm")).set(name, "1")
    if shape.transform.rotation or picture.rotation:
        result.rotation = shape.transform.rotation + picture.rotation
    if shape.style.shadow and not shape.style.fill:
        # The shadow of draw.io is the one of everything that a shape shows
        add_shadow(ET.SubElement(result._element.spPr, a("effectLst")), shape.style.shadow)
    return result


def _whole_px(emu: float) -> Optional[int]:
    return int(emu / EMU_PER_PX) if emu else None
