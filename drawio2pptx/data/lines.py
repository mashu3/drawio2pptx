"""
Dash patterns and arrowheads of draw.io, and what they are called in PowerPoint
"""
from typing import Dict, Optional, Tuple

from ..model.intermediate import Arrow

# Dash pattern mapping (draw.io → DrawingML prstDash)
DASH_PATTERN_MAP: Dict[str, str] = {
    'dashed': 'dash',
    'dash': 'dash',
    'dotted': 'dot',
    'dot': 'dot',
    'dashDot': 'dashDot',
    'dashdot': 'dashDot',
    'dashDotDot': 'lgDashDotDot',
    'dashdotdot': 'lgDashDotDot',
    'longDash': 'lgDash',
    'longdash': 'lgDash',
    'longDashDot': 'lgDashDot',
    'longdashdot': 'lgDashDot',
    'solid': 'solid',
    'none': 'solid',
}


# Hatchings (draw.io → DrawingML pattFill)
FILL_PATTERNS: Dict[str, str] = {
    "hachure": "wdUpDiag",
    "hatch": "wdUpDiag",
    "zigzag": "wdUpDiag",
    "cross-hatch": "openDmnd",
    "dots": "pct20",
    "dashed": "dashUpDiag",
    "zigzag-line": "zigZag",
}


# Arrowheads that PowerPoint has: their name there, and how long and wide they are in draw.io, each as a part of
# the size in the style and a part of the line width. All others are drawn as shapes (see geom/arrowheads.py).
# Diamonds are among them, because the ones of PowerPoint lie half behind the end of the line
_ARROWS: Dict[str, Tuple[str, Tuple[float, float], Tuple[float, float]]] = {
    "classic": ("stealth", (1.0, 3.24), (1.0, 3.24)),
    "classicthin": ("stealth", (1.0, 3.5), (0.67, 2.63)),
    "block": ("triangle", (1.0, 2.62), (1.0, 2.62)),
    "blockthin": ("triangle", (1.0, 2.62), (0.67, 2.06)),
    "open": ("arrow", (1.0, 1.0), (1.0, 1.0)),
    "openthin": ("arrow", (1.0, 1.0), (0.67, 0.67)),
    "oval": ("oval", (1.0, 1.0), (1.0, 1.0)),
}

# The sizes of arrowheads in PowerPoint, in line widths. For thin lines they are those of a line of 2 pt
_ARROW_SIZES = {"sm": 2.0, "med": 3.0, "lg": 5.0}
_LEAST_WIDTH = 8 / 3

# How far the size may be off (as a part of it) before an arrowhead is drawn as a shape
_TOLERANCE = 0.35

# Size (px) of arrowheads in draw.io if the style has none
DEFAULT_ARROW_SIZE = 6.0


def map_dash_pattern(drawio_dash: Optional[str]) -> Optional[str]:
    """
    Map dash pattern
    
    Args:
        drawio_dash: draw.io dash pattern name
    
    Returns:
        DrawingML prstDash value, or None
    """
    if not drawio_dash:
        return None
    
    return DASH_PATTERN_MAP.get(drawio_dash.lower(), None)


# Arrowheads that look the same whether they are filled or not
_OPEN_ARROWS = ("open", "openthin")


def find_native_arrow(arrow: Optional[Arrow], line_width: float) -> Optional[Tuple[str, str, str]]:
    """
    Return the arrowhead of PowerPoint (type, width, length) that looks like one of draw.io, or None.

    PowerPoint has no hollow or hatched ones, none with a color or opacity of their own, and only three sizes.
    """
    name = arrow.type.lower() if arrow else ""
    if name not in _ARROWS or arrow.fill or arrow.stroke or arrow.pattern or not (arrow.filled or name in _OPEN_ARROWS):
        return None
    if arrow.line_width is not None or arrow.fill_opacity is not None and name not in _OPEN_ARROWS:
        return None
    size = max(DEFAULT_ARROW_SIZE if arrow.size is None else arrow.size, 1.0)
    look, *parts = _ARROWS[name]
    steps = []
    for of_size, of_width in parts:
        wanted = size * of_size + line_width * of_width
        differences = {
            step: abs(factor * max(line_width, _LEAST_WIDTH) - wanted) for step, factor in _ARROW_SIZES.items()
        }
        best = min(differences, key=differences.get)
        if differences[best] > wanted * _TOLERANCE:
            return None
        steps.append(best)
    length, width = steps
    return look, width, length
