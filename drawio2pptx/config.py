"""
Configuration and policy module

Settings of a conversion (such as DPI and font replacements), and the size of slides
"""
from dataclasses import dataclass
from pathlib import Path
from typing import Dict, Optional, Tuple


# Slide size if the page has none (4:3, the default of python-pptx), and the smallest and
# largest one PowerPoint opens (1 and 56 inches)
DEFAULT_SLIDE_SIZE_PX: Tuple[float, float] = (960.0, 720.0)
MIN_SLIDE_SIZE_PX: float = 96.0
MAX_SLIDE_SIZE_PX: float = 5376.0

# Space (px) around a diagram that is larger than its page
SLIDE_MARGIN_PX: float = 20.0


@dataclass
class ConversionConfig:
    """Conversion configuration"""
    # DPI setting (default 192)
    dpi: float = 192.0

    # Local cache for URL image fetch / SVG->PNG conversion.
    # If enabled, conversion results are stored as PNG files.
    image_cache_enabled: bool = True
    image_cache_dir: str = str(Path.home() / ".cache" / "drawio2pptx" / "images")
    
    # Folder of the local images that may be read. Others are left out, because a diagram from someone else
    # could otherwise pull files of the person who converts it into the presentation.
    image_dir: Optional[str] = None

    # Whether images are loaded from the addresses in a diagram. A server that converts diagrams of others should
    # not do so, because it would open any address for them, also those of its own network.
    web_images: bool = True

    # Font replacement map
    font_replacements: Dict[str, str] = None
    
    # Whether to warn about shapes that cannot be drawn as in draw.io
    warn_unsupported_effects: bool = True
    
    def __post_init__(self):
        if self.font_replacements is None:
            self.font_replacements = {}


# Default configuration instance
default_config = ConversionConfig()
