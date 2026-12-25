"""Test module for image utilities"""

from urllib.parse import quote

import pytest
import base64
from drawio2pptx.media.image_utils import extract_data_uri_image, is_svg_image, svg_to_png


def test_extract_data_uri_image_base64():
    """Test extracting image from base64 data URI"""
    # Create a simple test image data
    test_data = b"test image data"
    encoded = base64.b64encode(test_data).decode('utf-8')
    data_uri = f"data:image/png;base64,{encoded}"
    
    result = extract_data_uri_image(data_uri)
    assert result == test_data


def test_extract_data_uri_image_url_encoded():
    """Test extracting image from URL-encoded data URI"""
    test_data = "test image data"
    data_uri = f"data:image/png,{test_data}"
    
    result = extract_data_uri_image(data_uri)
    assert result == test_data.encode('utf-8')


def test_extract_data_uri_image_invalid():
    """Test extract_data_uri_image with invalid input"""
    assert extract_data_uri_image(None) is None
    assert extract_data_uri_image("") is None
    assert extract_data_uri_image("not a data uri") is None
    assert extract_data_uri_image("data:") is None


def test_extract_data_uri_image_malformed():
    """Test extract_data_uri_image with malformed data URI"""
    # Missing comma
    result = extract_data_uri_image("data:image/png;base64")
    assert result is None


def test_svg_to_png():
    pytest.importorskip("cairosvg", reason="The Cairo library is not installed", exc_type=OSError)
    result = svg_to_png("<svg></svg>")
    assert result is None




@pytest.mark.parametrize("data", [b"\x89PNG binary", b"\xff\xd8\xff JPEG", b"<svg/>"])
def test_base64_images_without_the_base64_marker(data):
    """draw.io writes data:image/png,<base64>, because ";" separates style entries."""
    mime = "svg+xml" if data.startswith(b"<svg") else "png"
    encoded = base64.b64encode(data).decode()
    assert extract_data_uri_image(f"data:image/{mime},{encoded}") == data
    assert extract_data_uri_image(f"data:image/{mime},{quote(encoded, safe='')}") == data


def test_url_encoded_svg():
    assert extract_data_uri_image("data:image/svg+xml,%3Csvg%2F%3E") == b"<svg/>"


def test_svg_is_recognized_by_type_not_by_chance():
    """Base64 data can contain the letters "svg"."""
    assert not is_svg_image(b"\x89PNG", data_uri="data:image/png,aaSVGaaa")
    assert is_svg_image(b"x", data_uri="data:image/svg+xml,aaaa")
