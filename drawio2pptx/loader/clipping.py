"""
Cuts images as the clipPath of draw.io says. It has the form of a CSS clip-path, with all lengths in percent.
"""
import re
from typing import List, Mapping

from ..data.shapes import corner_radius
from ..model.intermediate import Picture
from .frames import arc

_ARGUMENTS = re.compile(r"\(([^)]+)\)")
_NUMBER = re.compile(r"\s*([-+]?(?:\d+\.?\d*|\.\d+))")


def _ellipse(x: float, y: float, rx: float, ry: float) -> List[tuple]:
    return [("M", x - rx, y), *(arc(x, y, rx, ry, angle, angle + 90) for angle in (180, 270, 0, 90)), ("Z",)]


def _round_box(w: float, h: float, rx: float, ry: float) -> List[tuple]:
    corners = ((rx, ry, 180), (w - rx, ry, 270), (w - rx, h - ry, 0), (rx, h - ry, 90))
    starts = ((0.0, ry), (w - rx, 0.0), (w, h - ry), (rx, h))
    commands: List[tuple] = []
    for (x, y, angle), start in zip(corners, starts):
        commands += [("L" if commands else "M", *start), arc(x, y, rx, ry, angle, angle + 90)]
    return [*commands, ("Z",)]


def clip_picture(picture: Picture, style: Mapping[str, str], is_round: bool) -> None:
    """
    Set which part of an image is visible, and its outline. draw.io makes this part as large as the shape.

    Args:
        is_round: Whether rounded=1 makes the corners round
    """
    w, h = picture.w, picture.h
    text = style.get("clipPath", "none")
    text = "" if text == "none" else text
    radius = corner_radius(style, w, h) if is_round and style.get("rounded") == "1" else 0.0
    if radius > 0:
        share = f" round {100 * radius / min(w, h)}%"
        if not text:
            text = f"inset(0% 0% 0% 0%{share})"
        elif text.startswith("inset") and "round" not in text:
            text = text.replace(")", f"{share})", 1)
    match = _ARGUMENTS.search(text)
    if not match or w <= 0 or h <= 0:
        return
    words = re.split("[ ,]+", match.group(1))

    def value(index: int) -> float:
        word = words[min(index, len(words) - 1)]
        number = _NUMBER.match(word)
        if number:
            return max(0.0, min(1.0, float(number.group(1)) / 100))
        return {"center": 0.5, "top": 0.0, "left": 0.0}.get(word, 1.0)

    # The visible part, as shares of the image
    if text.startswith("polygon"):
        values = [value(index) for index in range(len(words) // 2 * 2)]
        xs, ys = values[::2], values[1::2]
        if not xs:
            return
        x, y = min(xs), min(ys)
        width, height = max(xs) - x, max(ys) - y
    elif text.startswith(("circle", "ellipse")):
        is_circle = text.startswith("circle")
        rx, ry = value(0), value(0 if is_circle else 1)
        x, y = value(2 if is_circle else 3) - rx, value(3 if is_circle else 4) - ry
        width, height = 2 * rx, 2 * ry
    elif text.startswith("inset"):
        x, y = value(3), value(0)
        width, height = 1 - value(1) - x, 1 - y - value(2)
    else:
        return
    if width < 0.001 or height < 0.001:
        return
    crop = (x, y, 1 - x - width, 1 - y - height)
    picture.crop = tuple(0.0 if abs(share) < 1e-9 else share for share in crop)
    if text.startswith("polygon"):
        picture.clip = [
            ("L" if index else "M", (px - x) / width * w, (py - y) / height * h)
            for index, (px, py) in enumerate(zip(xs, ys))
        ] + [("Z",)]
    elif text.startswith("inset"):
        share = value(5) if len(words) > 5 and words[4] == "round" else 0.0
        if share > 0:
            picture.clip = _round_box(w, h, min(share / width, 0.5) * w, min(share / height, 0.5) * h)
    else:
        picture.clip = _ellipse(w / 2, h / 2, w / 2, h / 2)
