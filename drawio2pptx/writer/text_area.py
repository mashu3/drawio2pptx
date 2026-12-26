"""
The area for text in PowerPoint's own shapes.

draw.io uses the whole bounds of a shape, but most shapes of PowerPoint keep text away from their outline.
"""
from typing import Dict, Sequence, Tuple

Insets = Tuple[float, float, float, float]  # top, left, bottom, right

_CORNER = 0.29289  # Between the corner of a box and a circle in it, as a part of the radius

# What shapes with a fixed form keep free, as fractions of the height, width, height and width
_FIXED: Dict[str, Insets] = {
    "ellipse": (_CORNER / 2, _CORNER / 2, _CORNER / 2, _CORNER / 2),
    "smileyFace": (_CORNER / 2, _CORNER / 2, _CORNER / 2, _CORNER / 2),
    "diamond": (0.25, 0.25, 0.25, 0.25),
    "flowChartDecision": (0.25, 0.25, 0.25, 0.25),
    "triangle": (0.5, 0.25, 0.0, 0.25),
    "flowChartExtract": (0.5, 0.25, 0.0, 0.25),
    "flowChartMerge": (0.0, 0.25, 0.5, 0.25),
    "rtTriangle": (7 / 12, 1 / 12, 1 / 12, 5 / 12),
    "pentagon": (0.23607, 0.19098, 0.0, 0.19098),
    "cloud": (3262 / 43200, 2977 / 43200, 4263 / 21600, 4513 / 21600),
    "star4": (0.41161, 0.41161, 0.41161, 0.41161),
    "star5": (0.38197, 0.30902, 0.23606, 0.30902),
    "star6": (0.25, 0.16667, 0.25, 0.16667),
    "star8": (0.15355, 0.15355, 0.15355, 0.15355),
    "flowChartDocument": (0.0, 0.0, 4278 / 21600, 0.0),
    "flowChartPunchedTape": (0.2, 0.0, 0.2, 0.0),
    "flowChartInputOutput": (0.0, 0.2, 0.0, 0.2),
    "flowChartManualInput": (0.2, 0.0, 0.0, 0.0),
    "flowChartOnlineStorage": (0.0, 1 / 6, 0.0, 1 / 6),
    "flowChartPredefinedProcess": (0.0, 0.125, 0.0, 0.125),
    "flowChartInternalStorage": (0.125, 0.125, 0.0, 0.0),
}


def text_area_insets(preset: str, adjustments: Sequence[float], w: float, h: float) -> Insets:
    """What a shape itself keeps free around its text (px)."""
    if preset in _FIXED:
        top, left, bottom, right = _FIXED[preset]
        return top * h, left * w, bottom * h, right * w
    side = min(w, h)
    if preset == "octagon":
        corner = side * _CORNER / 2
        return corner, corner, corner, corner
    if not adjustments:
        return 0.0, 0.0, 0.0, 0.0
    size = side * adjustments[0]
    if preset == "roundRect":
        corner = min(size, side / 2) * _CORNER
        return corner, corner, corner, corner
    if preset == "can":
        return size, 0.0, size / 2, 0.0
    slant = min(size / w, 1.0)
    if preset == "parallelogram":
        part = (1 + 5 * slant) / 12
        return part * h, part * w, part * h, part * w
    if preset == "trapezoid":
        part = 2 * slant / 3
        return part * h, part * w, 0.0, part * w
    if preset == "hexagon":
        part = (2 + 8 * slant if slant <= 0.25 else 1 + 12 * slant) / 24
        return part * h, part * w, part * h, part * w
    if preset == "chevron":
        return (0.0, slant * w, 0.0, slant * w) if slant < 0.5 else (0.0, 0.0, 0.0, 0.0)
    if preset == "rightArrow":
        free = h * (1 - adjustments[0]) / 2
        return free, 0.0, free, side * adjustments[1] * adjustments[0]
    return 0.0, 0.0, 0.0, 0.0
