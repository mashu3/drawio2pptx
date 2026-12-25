"""
Reads the style of draw.io cells, such as "ellipse;fillColor=#FF0000;".
"""
import re
from functools import lru_cache
from typing import Dict, Optional

from lxml import etree as ET
from lxml import html as lxml_html

from ..data.shapes import NAMED_STYLES, SHAPE_NAMES, UNPREFIXED_SHAPES
from ..logger import ConversionLogger
from .color import ColorParser


@lru_cache(maxsize=4096)
def _parse_style(style_str: str) -> Dict[str, str]:
    entries = (part.split("=", 1) for part in style_str.split(";") if "=" in part)
    return {key.strip(): value.strip() for key, value in entries}


class StyleExtractor:
    """Extract style properties from mxCell elements"""
    
    # Font style bit flags: bit position -> attribute name
    _FONT_STYLE_BITS: dict[int, str] = {
        0: 'bold',
        1: 'italic',
        2: 'underline',
        3: 'strike',
    }
    
    def __init__(self, color_parser: Optional[ColorParser] = None, logger: Optional[ConversionLogger] = None):
        """
        Args:
            color_parser: ColorParser instance (creates new one if None)
            logger: ConversionLogger instance (optional)
        """
        self.color_parser = color_parser or ColorParser()
        self.logger = logger
    
    def extract_style_value(self, style_str: str, key: str) -> Optional[str]:
        """Extract value for specified key from style string"""
        return _parse_style(style_str or "").get(key)

    def extract_style_values(self, style_str: str) -> Dict[str, str]:
        """Return all key=value entries of a style string. The last one counts if a key is repeated."""
        return dict(_parse_style(style_str or ""))

    def expand_named_style(self, style_str: str) -> str:
        """Add what the named styles in a style string (text, image, label) stand for."""
        given = self.extract_style_values(style_str)
        defaults: Dict[str, str] = {}
        for name in style_str.split(";"):
            defaults.update(NAMED_STYLES.get(name.strip(), {}))
        extra = [f"{key}={value}" for key, value in defaults.items() if key not in given]
        return ";".join([style_str.rstrip(";"), *extra]) if extra else style_str

    def is_text_style(self, style_str: str) -> bool:
        """Return True when the cell is a draw.io text shape."""
        if not style_str:
            return False
        parts = [p.strip().lower() for p in style_str.split(";") if p.strip()]
        if parts and parts[0] == "text":
            return True
        shape_type = self.extract_style_value(style_str, "shape")
        return bool(shape_type and shape_type.strip().lower() == "text")
    
    def is_group_style(self, style_str: str) -> bool:
        """Return True for draw.io's "group" style, which has no fill and no border by default."""
        return "group" in (part.strip() for part in (style_str or "").split(";"))

    def extract_style_float(self, style_str: str, key: str, default: Optional[float] = None) -> Optional[float]:
        """Extract float value from style string"""
        value_str = self.extract_style_value(style_str, key)
        if value_str:
            try:
                return float(value_str)
            except ValueError:
                pass
        return default
    
    def _parse_font_style(self, font_style_str: Optional[str]) -> dict[str, bool]:
        """
        Parse font style bit flags
        
        Args:
            font_style_str: Font style string (integer as string)
        
        Returns:
            Dictionary with 'bold', 'italic', 'underline', 'strike' keys
        """
        result = dict.fromkeys(self._FONT_STYLE_BITS.values(), False)
        if font_style_str:
            try:
                font_style_int = int(font_style_str) if font_style_str.isdigit() else 0
                for bit_pos, attr_name in self._FONT_STYLE_BITS.items():
                    if (font_style_int & (1 << bit_pos)) != 0:
                        result[attr_name] = True
            except (ValueError, TypeError):
                pass
        return result

    def _get_attr_or_style_value(self, cell: ET.Element, key: str) -> Optional[str]:
        """Get key from cell attribute or from style string. Returns None if missing."""
        val = cell.attrib.get(key)
        if val is not None:
            return val
        style = cell.attrib.get("style", "")
        return self.extract_style_value(style, key)

    def _parse_color_value(self, value: Optional[str], default: Optional[str] = None) -> Optional[str]:
        """Return a color as RRGGBB, or None if there is none. "default" stands for the given color."""
        low = (value or "").strip().lower()
        if low in ("", "none"):
            return None
        return default if low in ("default", "auto") else self.color_parser.parse(value.strip())

    def extract_fill_color(self, cell: ET.Element) -> Optional[str]:
        """Extract fillColor. Shapes are white if their style has none."""
        raw = self._get_attr_or_style_value(cell, "fillColor")
        color = self._parse_color_value(raw, default="FFFFFF")
        if color or (raw or "").strip().lower() == "none":
            return color
        style = cell.get("style", "")
        if cell.get("vertex") != "1" or self.is_text_style(style) or self.is_group_style(style):
            return None
        return "FFFFFF"

    def extract_gradient_color(self, cell: ET.Element) -> Optional[str]:
        """Extract gradientColor."""
        return self._parse_color_value(self._get_attr_or_style_value(cell, "gradientColor"), default="E0E0E0")

    def extract_gradient_direction(self, cell: ET.Element) -> Optional[str]:
        """Extract gradientDirection (north, south, east or west)."""
        return self.extract_style_value(cell.get("style", ""), "gradientDirection") or None

    def extract_swimlane_fill_color(self, cell: ET.Element) -> str:
        """Extract swimlaneFillColor (below the header), which is white by default."""
        raw = self.extract_style_value(cell.get("style", ""), "swimlaneFillColor")
        return self._parse_color_value(raw) or "FFFFFF"

    def extract_stroke_color(self, cell: ET.Element) -> str:
        """Extract strokeColor, which is black by default."""
        return self._parse_color_value(self._get_attr_or_style_value(cell, "strokeColor")) or "000000"

    def extract_no_stroke(self, cell: ET.Element) -> bool:
        """Detect strokeColor=none, set on the cell or implied by the group style."""
        raw = self._get_attr_or_style_value(cell, "strokeColor")
        if not raw and self.is_group_style(cell.attrib.get("style", "")):
            return True
        return raw is not None and raw.strip().lower() == "none"

    def extract_font_color(self, cell: ET.Element) -> Optional[str]:
        """Extract fontColor (also checks inside HTML tags)."""
        raw = self._get_attr_or_style_value(cell, "fontColor")
        if raw:
            parsed = self.color_parser.parse(raw)
            if parsed:
                return parsed
        # Get from style attribute in HTML tags (for Square/Circle support)
        value = cell.attrib.get("value", "")
        if value and "<font" in value:
            try:
                wrapped = f"<div>{value}</div>"
                parsed = lxml_html.fromstring(wrapped)
                font_tags = parsed.findall(".//font")
                for font_tag in font_tags:
                    font_style = font_tag.get("style", "")
                    if font_style and "color:" in font_style:
                        color_match = re.search(r'(?<![\w-])color:\s*([^;]+)', font_style)
                        if color_match:
                            color_value = color_match.group(1).strip()
                            parsed_color = self.color_parser.parse(color_value)
                            if parsed_color:
                                return parsed_color
            except Exception as e:
                if self.logger:
                    self.logger.debug(f"Failed to parse font color from HTML: {e}")
        
        return None

    def extract_label_background_color(self, cell: ET.Element) -> Optional[str]:
        """Extract labelBackgroundColor (draw.io label background color; equivalent to highlight)."""
        return self._parse_color_value(self._get_attr_or_style_value(cell, "labelBackgroundColor"))

    def extract_shadow(self, cell: ET.Element, mgm_root: Optional[ET.Element]) -> bool:
        """Extract shadow setting."""
        val = self._get_attr_or_style_value(cell, "shadow")
        if val is not None and val.strip() == "1":
            return True
        if mgm_root is not None:
            mgm_shadow = mgm_root.attrib.get("shadow")
            if mgm_shadow == "1":
                return True
        
        return False
    
    def extract_shape_type(self, cell: ET.Element) -> str:
        """Extract and normalize shape type"""
        style = cell.attrib.get("style", "")

        # Prefer explicit "shape=..." when present.
        # draw.io sometimes emits e.g. "ellipse;shape=cloud;..." where the first token is generic.
        shape_type = self.extract_style_value(style, "shape")
        if shape_type:
            shape_type = shape_type.lower()
            if shape_type == "swimlane":
                return "swimlane"
            # draw.io flowchart: "Predefined process" is often represented as shape=process with backgroundOutline=1.
            # Map it to a dedicated pseudo-type so we can use PowerPoint's predefined-process shape.
            if shape_type == "process":
                try:
                    bg_outline = self.extract_style_value(style, "backgroundOutline")
                    if (bg_outline or "").strip() == "1":
                        return "predefinedprocess"
                    # Some diagrams.net exports omit backgroundOutline for predefined process,
                    # but keep a non-zero "size" parameter. Treat it as predefined process
                    # to better match the expected appearance in PowerPoint.
                    size_value = self.extract_style_value(style, "size")
                    if size_value is not None:
                        try:
                            if float(size_value) > 0:
                                return "predefinedprocess"
                        except ValueError:
                            pass
                except Exception as e:
                    if self.logger:
                        self.logger.debug(f"Failed to check backgroundOutline: {e}")
            # Use dictionary mapping
            normalized = SHAPE_NAMES.get(shape_type)
            if normalized:
                return normalized
            # Keep rhombus/parallelogram/cloud/trapezoid/etc. as-is.
            return shape_type

        if style:
            first_part = style.split(";")[0].strip().lower()
            if first_part in SHAPE_NAMES:
                return SHAPE_NAMES[first_part]
            if first_part in UNPREFIXED_SHAPES:
                return first_part

        return "rectangle"

    def extract_opacity(self, style_str: str) -> Dict[str, float]:
        """Return the opacity (0 to 1) of the whole shape ("all"), its fill and its stroke. draw.io uses percent."""
        opacity, fill, stroke = (
            min(max(self.extract_style_float(style_str, key, 100.0) / 100, 0.0), 1.0)
            for key in ("opacity", "fillOpacity", "strokeOpacity")
        )
        return {"all": opacity, "fill": opacity * fill, "stroke": opacity * stroke}

    def extract_dash(self, style_str: str) -> Optional[str]:
        """Return the name of the dash pattern, or None for a solid line."""
        dashed = self.extract_style_value(style_str, "dashed")
        return "dashed" if dashed in ("1", "true") else dashed or None

    def extract_word_wrap(self, style_str: str) -> bool:
        """Whether lines wrap. draw.io does this only for whiteSpace=wrap."""
        return (self.extract_style_value(style_str, "whiteSpace") or "").lower() == "wrap"
