"""
Converts draw.io color strings
"""
import re
from typing import Optional

from PIL import ImageColor
from pptx.dml.color import RGBColor


class ColorParser:
    """Convert draw.io color strings to RGBColor"""
    
    @staticmethod
    def parse(color_str: Optional[str]) -> Optional[RGBColor]:
        """
        Convert draw.io color string to RGBColor
        
        Args:
            color_str: Color string (#RRGGBB, #RGB, rgb(r,g,b), light-dark(...), etc.)
        
        Returns:
            RGBColor object, or None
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
                # Expand short form (#RGB)
                r = int(hex_val[0] * 2, 16)
                g = int(hex_val[1] * 2, 16)
                b = int(hex_val[2] * 2, 16)
            else:
                r = int(hex_val[0:2], 16)
                g = int(hex_val[2:4], 16)
                b = int(hex_val[4:6], 16)
            return RGBColor(r, g, b)
        
        # rgb(r, g, b) format
        rgb_match = re.match(r'^rgb\s*\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)\s*\)$', color_str)
        if rgb_match:
            r = int(rgb_match.group(1))
            g = int(rgb_match.group(2))
            b = int(rgb_match.group(3))
            return RGBColor(r, g, b)
        
        # CSS color names
        if color_str.lower() in ImageColor.colormap:
            return RGBColor(*ImageColor.getrgb(color_str))
        
        return None
