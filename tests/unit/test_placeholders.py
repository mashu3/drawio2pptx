"""Placeholders in labels that depend on the time."""
import datetime

import pytest

from drawio2pptx.loader.placeholders import _format_date


@pytest.mark.parametrize("pattern, expected", [
    ("yyyy-mm-dd", "2026-03-05"),
    ("dddd, mmmm d, yyyy", "Thursday, March 5, 2026"),
    ("ddd d mmm yy", "Thu 5 Mar 26"),
    ("h:MM TT", "2:07 PM"),
    ("HH:MM:ss", "14:07:09"),
    ("d.m. 'at' H 'h'", "5.3. at 14 h"),
])
def test_format_date(pattern, expected):
    assert _format_date(datetime.datetime(2026, 3, 5, 14, 7, 9), pattern) == expected
