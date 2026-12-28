"""
Converts draw.io color strings
"""
import re
from typing import Iterable, Optional, Tuple

from PIL import ImageColor

_HEX_RE = re.compile(r"#(?:([0-9A-F]{3})|([0-9A-F]{6})([0-9A-F]{2})?)", re.IGNORECASE)
_NUMBER = r"\s*([\d.]+)"
_COMMA = r"(?:\s*,|(?=\s))"
_ALPHA = r"(?:\s*[,/]\s*([\d.]+)(%?))?\s*\)"
_RGB_RE = re.compile(rf"rgba?\s*\({_NUMBER}{_COMMA}{_NUMBER}{_COMMA}{_NUMBER}{_ALPHA}", re.IGNORECASE)
_HSL_RE = re.compile(rf"hsla?\s*\({_NUMBER}(?:deg)?{_COMMA}{_NUMBER}%{_COMMA}{_NUMBER}%{_ALPHA}", re.IGNORECASE)


def _to_hex(parts: Iterable[float]) -> str:
    return "".join(f"{min(int(part + 0.5), 255):02X}" for part in parts)


def _hsl_to_rgb(hue: float, saturation: float, lightness: float) -> Iterable[float]:
    saturation, lightness = min(saturation, 100.0) / 100, min(lightness, 100.0) / 100
    for offset in (0, 8, 4):
        k = (offset + hue / 30) % 12
        yield 255 * (lightness - saturation * min(lightness, 1 - lightness) * max(-1.0, min(k - 3, 9 - k, 1.0)))


def _light_mode(text: Optional[str]) -> str:
    """Return the first color of light-dark(…, …), and any other text unchanged."""
    text = (text or "").strip()
    match = re.fullmatch(r"light-dark\s*\((.*)\)", text)
    if match is None:
        return text
    inner, depth = match.group(1), 0
    for index, char in enumerate(inner):
        if char == "(":
            depth += 1
        elif char == ")":
            depth -= 1
        elif char == "," and depth == 0:
            return _light_mode(inner[:index])
    return _light_mode(inner)


class ColorParser:
    """Convert draw.io color strings to RRGGBB"""

    @staticmethod
    def _split(color_str: Optional[str]) -> Tuple[Optional[str], float]:
        """Return a color as RRGGBB, or None, and its opacity (0 to 1)."""
        text = _light_mode(color_str)
        hex_match = _HEX_RE.fullmatch(text)
        if hex_match:
            short, long, alpha = hex_match.groups()
            color = "".join(digit * 2 for digit in short) if short else long
            return color.upper(), int(alpha, 16) / 255 if alpha else 1.0
        for pattern in (_RGB_RE, _HSL_RE):
            match = pattern.fullmatch(text)
            if match:
                try:
                    parts = [float(value) for value in match.groups()[:3]]
                    alpha = float(match.group(4)) / (100 if match.group(5) else 1) if match.group(4) else 1.0
                except ValueError:
                    return None, 1.0
                return _to_hex(parts if pattern is _RGB_RE else _hsl_to_rgb(*parts)), min(alpha, 1.0)
        if text.lower() in ImageColor.colormap:
            return "%02X%02X%02X" % ImageColor.getrgb(text)[:3], 1.0
        return None, 1.0

    @staticmethod
    def parse(color_str: Optional[str]) -> Optional[str]:
        """
        Convert draw.io color string to RRGGBB

        Args:
            color_str: Color string (#RRGGBB, #RGB, rgb(r,g,b), hsl(h,s%,l%), light-dark(...), etc.)

        Returns:
            Color as RRGGBB, or None
        """
        return ColorParser._split(color_str)[0]

    @staticmethod
    def parse_alpha(color_str: Optional[str]) -> float:
        """The opacity (0 to 1) that a color such as rgba(255, 0, 0, 0.5) contains."""
        return ColorParser._split(color_str)[1]
