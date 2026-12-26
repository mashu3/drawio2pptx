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


# Arrow type mapping (draw.io → PowerPoint)
ARROW_TYPE_MAP: Dict[str, Tuple[str, str, str]] = {
    # (type, w, len) format. All others are drawn as shapes (see writer/markers.py)
    'classic': ('stealth', 'med', 'med'),
    'block': ('triangle', 'med', 'med'),
    'classicthin': ('stealth', 'sm', 'sm'),
    'blockthin': ('triangle', 'sm', 'sm'),
    # PowerPoint supports an "arrow" line-end type which corresponds to an open arrow head.
    'open': ('arrow', 'med', 'med'),
    'openthin': ('arrow', 'sm', 'sm'),
    'oval': ('oval', 'med', 'med'),
    'diamond': ('diamond', 'med', 'med'),
    'diamondthin': ('diamond', 'sm', 'sm'),
    'none': None,
}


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


def is_native_arrow(arrow: Arrow) -> bool:
    """Whether PowerPoint has this arrowhead. It has no hollow ones, and none with a color of their own."""
    name = arrow.type.lower()
    if arrow.fill or arrow.stroke:
        return False
    return bool(ARROW_TYPE_MAP.get(name)) and (arrow.filled or name in _OPEN_ARROWS)


def map_arrow_type(drawio_arrow: Optional[str]) -> Optional[Tuple[str, str, str]]:
    """
    Map arrow type
    
    Args:
        drawio_arrow: draw.io arrow type name
    
    Returns:
        (type, w, len) tuple, or None
    """
    if not drawio_arrow or drawio_arrow.lower() == "none":
        return None
    
    return ARROW_TYPE_MAP.get(drawio_arrow.lower())


def map_arrow_size_px_to_pptx(size_px: Optional[float]) -> Optional[str]:
    """
    Map draw.io marker size (startSize/endSize) in px to PowerPoint's discrete arrow size.

    PowerPoint supports only 'sm' / 'med' / 'lg' for line-end width/length.
    draw.io exposes a numeric marker size (often 6 by default). We approximate by thresholds.
    """
    if size_px is None:
        return None
    try:
        v = float(size_px)
    except Exception:
        return None
    if v <= 6.5:
        return "sm"
    if v <= 10.5:
        return "med"
    return "lg"


def map_arrow_type_with_size(drawio_arrow: Optional[str], size_px: Optional[float]) -> Optional[Tuple[str, str, str]]:
    """
    Map arrow type, optionally overriding (w, len) based on draw.io startSize/endSize.
    """
    base = map_arrow_type(drawio_arrow)
    if not base:
        return None
    override = map_arrow_size_px_to_pptx(size_px)
    if not override:
        return base
    arrow_type, _w, _len = base
    return (arrow_type, override, override)
