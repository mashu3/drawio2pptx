"""
Unit conversion module

Provides conversions between px/pt/EMU with precision management
"""
from pptx.util import Emu, Pt


# Conversion constants
EMU_PER_PX = 9525  # Conversion from screen pixels to EMU (assuming 96 DPI)
PT_PER_PX = 0.75   # For 96 DPI: 1px = 0.75pt
_MAX_EMU = 2 ** 31 - 1  # PowerPoint cannot open files with larger lengths

# Font size scale factor
# Scale for converting draw.io font size (points) to PowerPoint font size
# Considering coordinate transformation, font size also needs to be scaled
# Use same value as PT_PER_PX (for 96 DPI: 1px = 0.75pt)
FONT_SIZE_SCALE = PT_PER_PX  # 0.75


def px_to_emu(px: float) -> Emu:
    """
    Convert pixels to EMU. Lengths that are too large for PowerPoint are cut
    
    Args:
        px: Pixel value
    
    Returns:
        EMU object
    """
    return Emu(int(max(-_MAX_EMU, min(_MAX_EMU, px * EMU_PER_PX))))


def px_to_pt(px: float) -> Pt:
    """
    Convert pixels to points
    
    Args:
        px: Pixel value
    
    Returns:
        Pt object
    """
    return Pt(px * PT_PER_PX)


def scale_font_size_for_pptx(font_size_drawio: float) -> float:
    """
    Scale convert draw.io font size for PowerPoint
    
    Since draw.io and PowerPoint have different coordinate systems, font size also needs to be scaled.
    Considering coordinate transformation, font size also needs to be scaled similarly.
    
    Args:
        font_size_drawio: draw.io font size (draw.io units; often behaves like px)
    
    Returns:
        PowerPoint font size (points)
    """
    return font_size_drawio * FONT_SIZE_SCALE
