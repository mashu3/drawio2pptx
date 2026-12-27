"""Test module for configuration"""

from drawio2pptx.config import (
    ConversionConfig,
    default_config,
)
from drawio2pptx.data.lines import DASH_PATTERN_MAP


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


def test_default_config():
    """Test default_config instance"""
    assert isinstance(default_config, ConversionConfig)
