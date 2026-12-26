"""
Font replacement module
"""
import re
from typing import Optional

from .config import ConversionConfig, default_config

# draw.io's default font family
# In draw.io, Helvetica is used when font is not specified
# Falls back to Arial if Helvetica is not available
DRAWIO_DEFAULT_FONT_FAMILY = "Helvetica"

# Widths of the characters from " " to "~" in Helvetica and Arial, in thousandths of the font size
_WIDTHS = (
    278, 278, 355, 556, 556, 889, 667, 191, 333, 333, 389, 584, 278, 333, 278, 278, 556, 556, 556, 556, 556, 556, 556,
    556, 556, 556, 278, 278, 584, 584, 584, 556, 1015, 667, 667, 722, 722, 667, 611, 778, 722, 278, 500, 667, 556, 833,
    722, 778, 667, 778, 722, 667, 611, 722, 667, 944, 667, 667, 611, 278, 278, 278, 469, 556, 333, 556, 556, 500, 556,
    556, 278, 556, 556, 222, 222, 500, 222, 833, 556, 556, 556, 556, 333, 500, 278, 556, 500, 722, 500, 500, 500, 334,
    260, 334, 584,
)
# Names of fonts with East Asian characters. Many of them are written in these characters
_EAST_ASIAN_FONTS = re.compile(
    "[\u2e80-\ud7a3\uff01-\uffef]|meiryo|gothic|mincho|hiragino|biz ud|kosugi|sawarabi|zen (kaku|maru|old)|m ?plus|"
    "noto (sans|serif)( mono)? (cjk|jp|kr|sc|tc|hk)|source han|simsun|simhei|yahei|jhenghei|mingliu|pingfang|heiti|"
    "songti|kaiti|fangsong|malgun|batang|gulim|dotum|nanum", re.IGNORECASE,
)
_WESTERN_GOTHICS = re.compile("(century|franklin|letter|news|trade|copperplate) gothic", re.IGNORECASE)
_BOLD = 1.06  # How much wider bold text is
_MONOSPACED = 0.6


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


def east_asian_font(font_family: str, language: str) -> Optional[str]:
    """The font for East Asian text, or None for the one of the theme. PowerPoint does not choose well for other fonts."""
    if _EAST_ASIAN_FONTS.search(font_family) and not _WESTERN_GOTHICS.search(font_family):
        return font_family
    return "Microsoft YaHei" if language == "zh-CN" else None  # The theme has one with serifs


def char_width(char: str, font_family: Optional[str] = None, bold: bool = False) -> float:
    """Estimate the width of a character, relative to the font size."""
    if char > "\u2e7f":
        return 1.0
    if "courier" in (font_family or "").lower():
        return _MONOSPACED
    width = _WIDTHS[ord(char) - 32] if " " <= char <= "~" else _WIDTHS[0] if char == "\xa0" else 556
    return width / 1000 * (_BOLD if bold else 1.0)


def text_width(text: str, font_size: float, bold: bool = False) -> float:
    """Estimate the width of a line in the default font."""
    return font_size * sum(char_width(char, bold=bold) for char in text)
