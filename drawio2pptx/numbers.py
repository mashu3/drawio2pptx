"""
Numbers in diagrams.
"""
import math
import re
from typing import Optional


def parse_number(text: Optional[str]) -> Optional[float]:
    """Parse a decimal number. Returns None if the text is something else, such as "nan", or too large."""
    try:
        value = float(text)
    except (TypeError, ValueError):
        return None
    return value if math.isfinite(value) and "_" not in str(text) else None


def parse_count(text: Optional[str]) -> Optional[int]:
    """Parse a whole number without a sign. Returns None if the text is something else, or has more than 9 digits."""
    return int(text) if re.fullmatch("[0-9]{1,9}", text or "") else None
