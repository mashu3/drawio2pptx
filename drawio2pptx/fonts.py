"""
Font replacement module
"""
from typing import Optional
from .config import ConversionConfig, default_config

# draw.io's default font family
# In draw.io, Helvetica is used when font is not specified
# Falls back to Arial if Helvetica is not available
DRAWIO_DEFAULT_FONT_FAMILY = "Helvetica"


def replace_font(font_family: Optional[str], config: Optional[ConversionConfig] = None) -> Optional[str]:
    """
    Replace font (based on configuration)
    
    Args:
        font_family: Original font family name
        config: ConversionConfig instance (uses default_config if None)
    
    Returns:
        Replaced font family name
    """
    if not font_family:
        return None
    
    # Get replacement map from configuration
    config_to_use = config or default_config
    replacements = config_to_use.font_replacements
    
    if font_family in replacements:
        return replacements[font_family]
    
    return font_family
