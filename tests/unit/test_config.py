"""Test module for configuration"""

from drawio2pptx.config import (
    ConversionConfig,
    default_config,
)
from drawio2pptx.data.lines import ARROW_TYPE_MAP, DASH_PATTERN_MAP
from drawio2pptx.data.shapes import PARALLELOGRAM_SKEW


def test_conversion_config_default():
    """Test default ConversionConfig"""
    config = ConversionConfig()
    assert config.dpi == 192.0
    assert config.font_replacements == {}
    assert config.warn_unsupported_effects is True


def test_conversion_config_custom():
    """Test custom ConversionConfig"""
    config = ConversionConfig(
        dpi=120.0,
        font_replacements={'Arial': 'Helvetica'},
        warn_unsupported_effects=False,
    )
    assert config.dpi == 120.0
    assert config.font_replacements == {'Arial': 'Helvetica'}
    assert config.warn_unsupported_effects is False


def test_dash_pattern_map():
    """Test DASH_PATTERN_MAP contains expected mappings"""
    assert DASH_PATTERN_MAP['dashed'] == 'dash'
    assert DASH_PATTERN_MAP['dotted'] == 'dot'
    assert DASH_PATTERN_MAP['dashDot'] == 'dashDot'
    assert DASH_PATTERN_MAP['solid'] == 'solid'


def test_arrow_type_map():
    """Test ARROW_TYPE_MAP contains expected mappings"""
    assert ARROW_TYPE_MAP['classic'] == ('stealth', 'med', 'med')
    assert ARROW_TYPE_MAP['oval'] == ('oval', 'med', 'med')
    assert ARROW_TYPE_MAP['none'] is None


def test_default_config():
    """Test default_config instance"""
    assert isinstance(default_config, ConversionConfig)


def test_parallelogram_skew_constant():
    """PARALLELOGRAM_SKEW is in valid range for PPTX adjustments (0..0.49)."""
    assert PARALLELOGRAM_SKEW >= 0.0
    assert PARALLELOGRAM_SKEW <= 0.49
    assert isinstance(PARALLELOGRAM_SKEW, float)
