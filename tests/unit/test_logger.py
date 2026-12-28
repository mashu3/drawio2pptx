"""Test module for logger functionality"""

import pytest
from drawio2pptx.config import ConversionConfig
from drawio2pptx.logger import ConversionLogger, ConversionWarning, get_logger


def test_conversion_warning():
    """Test ConversionWarning dataclass"""
    warning = ConversionWarning(
        element_id="test-id",
        warning_type="unsupported_shape",
        message="Test warning",
        details={"key": "value"}
    )
    assert warning.element_id == "test-id"
    assert warning.warning_type == "unsupported_shape"
    assert warning.message == "Test warning"
    assert warning.details == {"key": "value"}


def test_conversion_logger_init():
    """Test ConversionLogger initialization"""
    logger = ConversionLogger(warn_unsupported=True)
    assert logger.warn_unsupported is True
    assert logger.warnings == []
    assert logger.logger is not None


@pytest.mark.parametrize("enabled", [True, False])
def test_unsupported_shapes_are_reported_unless_turned_off(enabled):
    logger = ConversionLogger(config=ConversionConfig(warn_unsupported_effects=enabled))
    logger.warn_unsupported_shape("a", "blob", "Shape is unknown: blob")
    assert [w.message for w in logger.get_warnings()] == ["Shape is unknown: blob"] * enabled


def test_conversion_logger_logging_methods():
    """Test logging methods (info, debug, error)"""
    logger = ConversionLogger()
    
    # These should not raise exceptions
    logger.info("Test info message")
    logger.debug("Test debug message")
    logger.error("Test error message")


def test_get_logger():
    """Test get_logger function"""
    logger = get_logger()
    assert isinstance(logger, ConversionLogger)


def test_warnings_have_no_control_characters(caplog):
    logger = ConversionLogger()
    logger.warning("a\x1b[31mb\nc\x9bd", element_id="e\x9b")
    logger.warn_image_failed(None, "x\x1b]0;y\x07")
    assert logger.warnings[0].message == "a [31mb c d"
    assert not any(ord(char) < 32 or 127 <= ord(char) < 160 for text in caplog.messages for char in text)
