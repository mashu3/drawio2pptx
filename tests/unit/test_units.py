"""Test module for unit conversions"""

from pptx.util import Emu, Pt
from drawio2pptx.geom.units import (
    px_to_emu,
    px_to_pt,
    scale_font_size_for_pptx,
    EMU_PER_PX,
    PT_PER_PX,
    FONT_SIZE_SCALE,
)


def test_px_to_emu():
    """Test pixel to EMU conversion"""
    result = px_to_emu(100.0)
    assert isinstance(result, Emu)
    assert result == Emu(100 * EMU_PER_PX)
    assert px_to_emu(1e12) == -px_to_emu(-1e12) == 2 ** 31 - 1


def test_px_to_pt():
    """Test pixel to point conversion"""
    result = px_to_pt(100.0)
    assert isinstance(result, Pt)
    assert abs(result.pt - (100.0 * PT_PER_PX)) < 0.001


def test_scale_font_size_for_pptx():
    """Test font size scaling for PowerPoint"""
    result = scale_font_size_for_pptx(12.0)
    expected = 12.0 * FONT_SIZE_SCALE
    assert abs(result - expected) < 0.001


def test_conversion_constants():
    """Test conversion constants"""
    assert EMU_PER_PX == 9525
    assert PT_PER_PX == 0.75
    assert FONT_SIZE_SCALE == 0.75
