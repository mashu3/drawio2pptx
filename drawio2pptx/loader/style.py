"""
Reads the style of draw.io cells, such as "ellipse;fillColor=#FF0000;".
"""
import re
from functools import lru_cache
from typing import Dict, List, Optional

from lxml import etree as ET
from lxml import html as lxml_html

from ..data.lines import FILL_PATTERNS
from ..data.shapes import EDGE_DEFAULTS, NAMED_STYLES, SHAPE_NAMES, UNPREFIXED_SHAPES
from ..logger import ConversionLogger
from ..model.intermediate import Shadow, Style
from ..numbers import parse_number
from .color import ColorParser


@lru_cache(maxsize=4096)
def _parse_style(style_str: str) -> Dict[str, str]:
    entries = (part.split("=", 1) for part in style_str.split(";") if "=" in part)
    return {key.strip(): value.strip() for key, value in entries}


# Colors that stand for another one: whether it is the one of the parent, its key (None for the same key), and what
# applies without it
_COLOR_REFERENCES = {
    "inherit": (True, None, None), "parentFillColor": (True, "fillColor", None),
    "parentStrokeColor": (True, "strokeColor", None),
    "fillColor": (False, "fillColor", "#ffffff"), "strokeColor": (False, "strokeColor", "#000000"),
}


def resolve_color_references(cells: List[ET._Element]) -> None:
    """Replace colors that stand for another one of the same cell or its parent. Without one, the default applies."""
    by_id = {cell.get("id"): cell for cell in cells}

    def find(cell: Optional[ET._Element], key: str, depth: int = 0) -> Optional[str]:
        value = _parse_style(cell.get("style") or "").get(key) if cell is not None else None
        if value not in _COLOR_REFERENCES or depth > len(cells):
            return None if value in _COLOR_REFERENCES else value
        of_parent, other, default = _COLOR_REFERENCES[value]
        if value == key:
            return None
        color = find(by_id.get(cell.get("parent")) if of_parent else cell, other or key, depth + 1)
        return default if color in (None, "default") and default else color

    for cell in reversed(cells):  # Those inside of others come last
        parts = (cell.get("style") or "").split(";")
        if not any(part.partition("=")[2] in _COLOR_REFERENCES for part in parts):
            continue
        result = []
        for part in parts:
            key, _, value = part.partition("=")
            color = find(cell, key.strip()) if value in _COLOR_REFERENCES else None
            if value not in _COLOR_REFERENCES:
                result.append(part)
            elif color is not None:
                result.append(f"{key}={color}")
        cell.set("style", ";".join(result))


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

    def expand_named_style(self, style_str: str, is_edge: bool = False) -> str:
        """Add what the named styles in a style string (text, image, label) stand for, and the defaults of connectors."""
        given = self.extract_style_values(style_str)
        defaults: Dict[str, str] = dict(EDGE_DEFAULTS) if is_edge else {}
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
        value = parse_number(self.extract_style_value(style_str, key))
        return default if value is None else value
    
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
        """Extract fillColor. Shapes are white if their style has none, and black if it is empty."""
        raw = self._get_attr_or_style_value(cell, "fillColor")
        if raw is not None and not raw.strip():
            return "000000"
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

    def extract_swimlane_fill_color(self, cell: ET.Element) -> Optional[str]:
        """Extract swimlaneFillColor (below the header). It has no fill by default."""
        raw = self.extract_style_value(cell.get("style", ""), "swimlaneFillColor")
        return self._parse_color_value(raw, default="FFFFFF")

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
        if "<font" in value and self.extract_style_value(cell.get("style", ""), "html") == "1":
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
        return self._parse_color_value(self._get_attr_or_style_value(cell, "labelBackgroundColor"), default="FFFFFF")

    def extract_shadow(self, cell: ET.Element, page: ET.Element) -> Optional[Shadow]:
        """Return the shadow set on a cell or on the whole page, or None."""
        if (self._get_attr_or_style_value(cell, "shadow") or "").strip() != "1" and page.get("shadow") != "1":
            return None
        return self.read_shadow(cell.get("style", ""))

    def read_shadow(self, style_str: str) -> Shadow:
        """The look of the shadow that a shape or its text has if it is switched on."""
        default = Shadow()
        return Shadow(
            color=self.color_parser.parse(self.extract_style_value(style_str, "shadowColor")) or default.color,
            dx=self.extract_style_float(style_str, "shadowOffsetX", default.dx),
            dy=self.extract_style_float(style_str, "shadowOffsetY", default.dy),
            blur=max(self.extract_style_float(style_str, "shadowBlur", default.blur), 0.0),
            opacity=min(max(self.extract_style_float(style_str, "shadowOpacity", default.opacity * 100) / 100, 0.0), 1.0),
        )

    def _extract_dash_pattern(self, style_str: str, stroke_width: float) -> Optional[List[float]]:
        """
        Return dashPattern in line widths. draw.io uses px if fixDash is on.

        The list is empty for the usual dashes, and None stands for a solid line: draw.io ignores a single number.
        """
        text = self.extract_style_value(style_str, "dashPattern")
        if not text:
            return []
        pattern = [number for number in map(parse_number, text.split()) if number is not None]
        if len(text.split()) < 2 or min(pattern, default=-1) < 0 or not any(pattern):
            return None
        scale = 1.0
        if self.extract_style_value(style_str, "fixDash") == "1":
            scale = 1 / stroke_width if stroke_width > 0 else 1.0
        return [value * scale for value in pattern * (1 + len(pattern) % 2)]

    def _extract_fill_pattern(self, style_str: str, fill: Optional[str]) -> Optional[str]:
        """Return the hatching, which is the default of sketched shapes, or None for a plain fill."""
        name = self.extract_style_value(style_str, "fillStyle") or "auto"
        sketched = self.extract_style_value(style_str, "sketch") == "1"
        if not sketched and name == "hachure":
            return None  # draw.io only has it for sketched shapes
        if name == "auto":
            return "hachure" if sketched and fill not in (None, "FFFFFF") else None
        return name if name in FILL_PATTERNS else None

    def build_style(self, cell: ET.Element, page: ET.Element, fill: Optional[str] = None) -> Style:
        """How a shape or connector is painted, except for the gradient."""
        style_str = cell.get("style", "")
        stroke_width = self.extract_style_float(style_str, "strokeWidth", 1.0)
        dash = self.extract_dash(style_str)
        dash_pattern = self._extract_dash_pattern(style_str, stroke_width) if dash else []
        cap, join = self.extract_style_value(style_str, "linecap"), self.extract_style_value(style_str, "linejoin")
        opacity = self.extract_opacity(style_str)
        no_stroke = self.is_text_style(style_str) or self.extract_no_stroke(cell)
        return Style(
            fill=fill,
            fill_pattern=self._extract_fill_pattern(style_str, fill),
            stroke=None if no_stroke else self.extract_stroke_color(cell),
            stroke_width=stroke_width,
            dash=None if dash_pattern is None else dash,
            dash_pattern=dash_pattern or [],
            line_cap=cap if cap in ("round", "square") else None,
            line_join=join if join in ("round", "bevel", "miter") else None,
            sketch="1" in (self.extract_style_value(style_str, key) for key in ("sketch", "comic")),
            fill_opacity=opacity["fill"] * self._extract_alpha(cell, "fillColor"),
            stroke_opacity=opacity["stroke"] * self._extract_alpha(cell, "strokeColor"),
            shadow=self.extract_shadow(cell, page),
        )

    def _extract_alpha(self, cell: ET.Element, key: str) -> float:
        return self.color_parser.parse_alpha(self._get_attr_or_style_value(cell, key))
    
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
            if shape_type == "process":  # Not the same as mxgraph.flowchart.process, a plain box
                return "predefinedprocess"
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
        return "dashed" if self.extract_style_value(style_str, "dashed") == "1" else None

    def extract_word_wrap(self, style_str: str) -> bool:
        """Whether lines wrap. draw.io does this only for whiteSpace=wrap."""
        return (self.extract_style_value(style_str, "whiteSpace") or "").lower() == "wrap"
