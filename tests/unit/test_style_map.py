"""Test module for style mapping"""
import pytest

from drawio2pptx.data.lines import find_native_arrow, map_dash_pattern
from drawio2pptx.model.intermediate import Arrow


def test_map_dash_pattern_none():
    """Test map_dash_pattern with None"""
    result = map_dash_pattern(None)
    assert result is None


def test_map_dash_pattern_valid():
    """Test map_dash_pattern with valid patterns"""
    assert map_dash_pattern("dashed") == "dash"
    assert map_dash_pattern("dotted") == "dot"
    assert map_dash_pattern("dashDot") == "dashDot"
    assert map_dash_pattern("solid") == "solid"


def test_map_dash_pattern_case_insensitive():
    """Test map_dash_pattern is case insensitive"""
    assert map_dash_pattern("DASHED") == "dash"
    assert map_dash_pattern("Dotted") == "dot"


def test_map_dash_pattern_invalid():
    """Test map_dash_pattern with invalid pattern"""
    result = map_dash_pattern("invalid_pattern")
    assert result is None


@pytest.mark.parametrize("name, size, line_width, expected", [
    ("classic", None, 1, ("stealth", "med", "med")),
    ("CLASSIC", 12, 1, ("stealth", "lg", "lg")),
    ("classicThin", None, 1, ("stealth", "sm", "med")),
    ("oval", None, 5, ("oval", "sm", "sm")),
    ("block", 30, 1, None),  # Larger than those of PowerPoint
    ("diamond", None, 1, None),
    ("ERmany", None, 1, None),
])
def test_native_arrow_has_the_closest_size(name, size, line_width, expected):
    assert find_native_arrow(Arrow(name, size=size), line_width) == expected


def test_hollow_and_colored_arrows_are_not_native():
    assert find_native_arrow(None, 1) is None
    assert find_native_arrow(Arrow("block", filled=False), 1) is None
    assert find_native_arrow(Arrow("open", filled=False), 1) == ("arrow", "med", "med")
    assert find_native_arrow(Arrow("block", fill="FF0000"), 1) is None
