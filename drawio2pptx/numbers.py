"""
Numbers in diagrams.
"""
import math
from typing import Optional


def parse_number(text: Optional[str]) -> Optional[float]:
    """Parse a decimal number. Returns None if the text is something else, such as "nan", or too large."""
    try:
        value = float(text)
    except (TypeError, ValueError):
        return None
    return value if math.isfinite(value) and "_" not in str(text) else None
