"""
Converts draw.io color strings
"""
import re
from typing import Optional

from PIL import ImageColor


class ColorParser:
    """Convert draw.io color strings to RRGGBB"""
    
    @staticmethod
    def parse(color_str: Optional[str]) -> Optional[str]:
        """
        Convert draw.io color string to RRGGBB
        
        Args:
            color_str: Color string (#RRGGBB, #RGB, rgb(r,g,b), light-dark(...), etc.)
        
        Returns:
            Color as RRGGBB, or None
        """
        if not color_str:
            return None
        
        color_str = color_str.strip()
        
        # Process light-dark(color1,color2) format (use light mode color)
        light_dark_match = re.match(r'^light-dark\s*\((.*)\)$', color_str)
        if light_dark_match:
            inner = light_dark_match.group(1)
            # Split by comma (ignore commas inside parentheses)
            parts = []
            depth = 0
            start = 0
            for i, char in enumerate(inner):
                if char == '(':
                    depth += 1
                elif char == ')':
                    depth -= 1
                elif char == ',' and depth == 0:
                    parts.append(inner[start:i].strip())
                    start = i + 1
            parts.append(inner[start:].strip())
            
            if len(parts) >= 1:
                # Use light mode color (first argument)
                light_color = parts[0]
                return ColorParser.parse(light_color)
        
        # Return None if "none"
        if color_str.lower() == "none":
            return None
        
        # Hexadecimal format (#RRGGBB or #RGB)
        hex_match = re.match(r'^#([0-9A-Fa-f]{3}|[0-9A-Fa-f]{6})$', color_str)
        if hex_match:
            hex_val = hex_match.group(1)
            if len(hex_val) == 3:
                hex_val = "".join(digit * 2 for digit in hex_val)
            return hex_val.upper()
        
        # rgb(r, g, b) format
        rgb_match = re.match(r'^rgb\s*\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)\s*\)$', color_str)
        if rgb_match:
            red, green, blue = (min(int(value), 255) for value in rgb_match.groups())
            return f"{red:02X}{green:02X}{blue:02X}"
        
        # CSS color names
        if color_str.lower() in ImageColor.colormap:
            return "%02X%02X%02X" % ImageColor.getrgb(color_str)[:3]
        
        return None
