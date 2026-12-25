"""
Configuration and policy module

Settings of a conversion (such as DPI and font replacements), constants and approximation tables
"""
from dataclasses import dataclass
from pathlib import Path
from typing import Dict, Tuple


# EMU conversion constants (conversion from screen pixels to EMU)
EMU_PER_PX = 9525
PT_PER_PX = 0.75  # Assumption: for 96 DPI

# Slide size if the page has none (4:3, the default of python-pptx), and the largest one PowerPoint opens (56 inches)
DEFAULT_SLIDE_SIZE_PX: Tuple[float, float] = (960.0, 720.0)
MAX_SLIDE_SIZE_PX: float = 5376.0

# Space (px) around a diagram that is larger than its page
SLIDE_MARGIN_PX: float = 20.0

# Default skew for parallelogram (MSO_SHAPE.PARALLELOGRAM) (approximately 0.0-0.5)
# Used when converting draw.io → PPTX to match shape appearance with connection point calculation.
PARALLELOGRAM_SKEW: float = 0.2

# Height (px) of the header of a swimlane if the style has no "startSize"
SWIMLANE_HEADER_PX: float = 23.0

# Space (px) draw.io leaves around a label if the style has no "spacing", and what it adds at the top and bottom
DRAWIO_LABEL_SPACING_PX: float = 2.0
DRAWIO_LABEL_EXTRA_TOP_PX: float = 5.0
DRAWIO_LABEL_EXTRA_BOTTOM_PX: float = 1.0


@dataclass
class ConversionConfig:
    """Conversion configuration"""
    # DPI setting (default 192)
    dpi: float = 192.0

    # Local cache for URL image fetch / SVG->PNG conversion.
    # If enabled, conversion results are stored as PNG files.
    image_cache_enabled: bool = True
    image_cache_dir: str = str(Path.home() / ".cache" / "drawio2pptx" / "images")
    
    # Font replacement map
    font_replacements: Dict[str, str] = None
    
    # Whether to warn about shapes that cannot be drawn as in draw.io
    warn_unsupported_effects: bool = True
    
    def __post_init__(self):
        if self.font_replacements is None:
            self.font_replacements = {}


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


# Arrow type mapping (draw.io → PowerPoint)
ARROW_TYPE_MAP: Dict[str, Tuple[str, str, str]] = {
    # (type, w, len) format. stealth = block arrow
    'classic': ('stealth', 'med', 'med'),
    'block': ('stealth', 'med', 'med'),
    'classicthin': ('stealth', 'sm', 'sm'),
    'blockthin': ('stealth', 'sm', 'sm'),
    # PowerPoint supports an "arrow" line-end type which corresponds to an open arrow head.
    'open': ('arrow', 'med', 'med'),
    'openthin': ('arrow', 'sm', 'sm'),
    'oval': ('oval', 'med', 'med'),
    'diamond': ('diamond', 'med', 'med'),
    'diamondthin': ('diamond', 'sm', 'sm'),
    'cross': ('stealth', 'med', 'med'),
    'crossthin': ('stealth', 'sm', 'sm'),
    'dash': ('triangle', 'sm', 'sm'),
    'dashthin': ('triangle', 'sm', 'sm'),
    'line': ('triangle', 'sm', 'sm'),
    'linethin': ('triangle', 'sm', 'sm'),
    'none': None,
}


# Default configuration instance
default_config = ConversionConfig()
