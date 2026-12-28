"""Test module for long texts that nobody writes, which must not take forever"""
import pytest

from drawio2pptx.loader.color import ColorParser
from drawio2pptx.loader.files import read_root
from drawio2pptx.loader.html_text import _parse_font_size, get_line_spacing, parse_length
from drawio2pptx.model.intermediate import VectorPart
from drawio2pptx.stencil.canvas import merge

LONG = 200_000


@pytest.mark.parametrize("text", ["1" * LONG + "x", "1 " * LONG, " " * LONG + "x"])
def test_long_lengths(text):
    assert parse_length(text, 12) is None
    assert get_line_spacing(text, 12) is None
    assert _parse_font_size(text) is None


@pytest.mark.parametrize("text, length", [
    ("12", 12), ("-1.5px", -1.5), (".5em", 6), ("3pt", 4), ("1.", None), ("-", None),
])
def test_lengths(text, length):
    assert parse_length(text, 12) == length


@pytest.mark.parametrize("text", [
    "rgb(1,2,3)", "rgb( 1 , 2 , 3 )", "rgb(1 2 3)", "RGB(1  2, 3)", "rgba(1,2,3,1)", "rgb(1 2 3 / 50%)",
])
def test_separators_of_colors(text):
    assert ColorParser.parse(text) == "010203"


@pytest.mark.parametrize("text", ["rgb(1" + " " * LONG + "x", "rgb(12 3)", "rgb(1,,2,3)", "hsl(1" + " " * LONG + "x"])
def test_broken_colors(text):
    assert ColorParser.parse(text) is None


@pytest.mark.parametrize("content", [b"%3Cmxfile" * LONG, b"stream\n" * LONG + b"endstream", b"stream\n" * LONG])
def test_long_pdf_files(content):
    assert len(read_root(b"%PDF-1.4\n" + content)) == 0


def test_icons_with_very_many_parts():
    parts = [VectorPart(commands=[("M", 0, 0), ("L", 1, 0), ("L", 1, 1), ("Z",)], fill="FF0000") for _ in range(3000)]
    assert len(merge(parts, 0, 0, 10, 10)) == 3000
