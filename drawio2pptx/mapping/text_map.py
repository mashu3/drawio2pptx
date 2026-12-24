"""
Text mapping module

HTML fragments → paragraph splitting, inline formatting → run splitting, bullet list processing
"""
import re
from dataclasses import replace
from typing import List, Optional
from lxml import html as lxml_html
from ..model.intermediate import TextParagraph, TextRun
from pptx.dml.color import RGBColor
from ..io.drawio_loader import ColorParser
from ..logger import get_logger


# Elements that start and end a line, as in a browser.
_BLOCK_TAGS = {
    "p", "div", "h1", "h2", "h3", "h4", "h5", "h6", "ul", "ol", "li", "dl", "dt", "dd",
    "table", "tr", "blockquote", "pre", "hr",
}

# Heading sizes relative to the label font size (HTML defaults).
_HEADING_SCALE = {"h1": 2.00, "h2": 1.50, "h3": 1.17, "h4": 1.00, "h5": 0.83, "h6": 0.67}

# Position of superscript and subscript in percent of the font size (PowerPoint defaults).
_BASELINES = {"sup": 30, "sub": -25}

# Whitespace that HTML collapses. A non-breaking space is not part of it.
_COLLAPSIBLE_SPACE = re.compile(r"[ \t\r\n\f]+")


class _ParagraphBuilder:
    """Collects the text of an HTML fragment line by line, in document order."""

    def __init__(self, base: TextRun):
        self.base = base
        self.paragraphs: List[TextParagraph] = []
        self._runs: List[TextRun] = []
        self._lists: List[dict] = []  # Open <ul> and <ol> elements, outermost first
        self._bullet: Optional[dict] = None  # Bullet of a list item without text yet

    def add_text(self, text: Optional[str], style: TextRun) -> None:
        text = _COLLAPSIBLE_SPACE.sub(" ", text or "")
        if not self._runs or self._runs[-1].text.endswith(" "):
            text = text.lstrip(" ")
        if text:
            self._runs.append(replace(style, text=text))

    def end_line(self, keep_empty: bool = False, space_after_pt: Optional[float] = None) -> None:
        if self._runs:
            self._runs[-1].text = self._runs[-1].text.rstrip(" ")
        runs = [run for run in self._runs if run.text]
        self._runs = []
        if runs or keep_empty:
            paragraph = TextParagraph(
                runs=runs or [replace(self.base, text="")],
                space_after_pt=space_after_pt,
                list_level=len(self._lists),
            )
            if self._bullet:
                paragraph.bullet_style = self._bullet["style"]
                paragraph.bullet_number = self._bullet["number"]
                self._bullet = None
            self.paragraphs.append(paragraph)

    def walk(self, elem, parent: TextRun) -> None:
        """Add the content of an element, which inherits the style of its parent."""
        tag = elem.tag
        style = _create_run_from_element(
            elem, "", parent.font_color, parent.font_family, parent.font_size, parent.font_color,
            parent.bold, parent.italic, parent.underline, self.base.font_family,
        )
        decoration = elem.get("style", "").lower().replace(" ", "")
        style.strike = parent.strike or tag in ("s", "strike", "del") or "line-through" in decoration
        style.link = elem.get("href") if tag == "a" else parent.link
        style.baseline = _BASELINES.get(tag, parent.baseline)
        space_after = None
        if tag in _HEADING_SCALE:
            style.bold = True
            if self.base.font_size is not None:
                style.font_size = float(self.base.font_size) * _HEADING_SCALE[tag]
                # Browsers leave a margin below headings
                space_after = max(3.0, style.font_size * 0.60)

        if tag in _BLOCK_TAGS:
            self.end_line()
        if tag in ("ul", "ol"):
            self._lists.append({"style": "number" if tag == "ol" else "bullet", "number": 0})
        elif tag == "li" and self._lists:
            self._lists[-1]["number"] += 1
            self._bullet = dict(self._lists[-1])
        self.add_text(elem.text, style)
        for child in elem:
            if child.tag == "br":
                # A line break at the end of a table cell has no effect
                if tag not in ("td", "th") or child.getnext() is not None or (child.tail or "").strip():
                    self.end_line(keep_empty=True)
            elif isinstance(child.tag, str):  # not a comment
                self.walk(child, style)
                if child.tag in ("td", "th"):
                    self.add_text(" ", style)
            self.add_text(child.tail, style)
        if tag in _BLOCK_TAGS:
            self.end_line(space_after_pt=space_after)
        if tag in ("ul", "ol"):
            self._lists.pop()
            self._bullet = None


def html_to_paragraphs(html_text: str, default_font_color: RGBColor = None,
                       default_font_family: Optional[str] = None,
                       default_font_size: Optional[float] = None) -> List[TextParagraph]:
    """
    Convert HTML fragment to paragraph list
    
    Args:
        html_text: HTML text
        default_font_color: Default font color
        default_font_family: Default font family
        default_font_size: Default font size
    
    Returns:
        List of paragraphs, one for each line that a browser would show (before wrapping)
    """
    if not html_text:
        return []
    
    base = TextRun(text=html_text, font_color=default_font_color,
                   font_family=default_font_family, font_size=default_font_size)
    try:
        builder = _ParagraphBuilder(base)
        builder.walk(lxml_html.fromstring(f"<div>{html_text}</div>"), base)
        return builder.paragraphs
    except Exception as e:
        # Process as plain text if parsing fails
        get_logger().debug(f"Failed to parse HTML text, falling back to plain text: {e}")
        return [TextParagraph(runs=[base])]


def _create_run_from_element(elem, text: str, default_font_color: RGBColor = None,
                             parent_font_family: Optional[str] = None,
                             parent_font_size: Optional[float] = None,
                             parent_font_color: Optional[RGBColor] = None,
                             parent_bold: bool = False,
                             parent_italic: bool = False,
                             parent_underline: bool = False,
                             default_font_family: Optional[str] = None) -> TextRun:
    """Create TextRun from element (extract font information, inherit parent element's style)"""
    # Use parent element's style as default (use default if parent is None or empty string)
    # Treat empty string as None
    effective_parent_font_family = parent_font_family if parent_font_family else None
    effective_default_font_family = default_font_family if default_font_family else None
    font_family = effective_parent_font_family or effective_default_font_family
    font_size = parent_font_size
    font_color = parent_font_color or default_font_color
    bold = parent_bold
    italic = parent_italic
    underline = parent_underline
    
    # Extract font information from <font> tag
    if elem.tag == 'font':
        # face attribute (font family)
        face_value = elem.get('face')
        font_family = face_value if face_value else None
        # size attribute (font size, relative value 1-7)
        size_attr = elem.get('size')
        if size_attr:
            try:
                size_int = int(size_attr)
                # Convert relative size to pt (1=8pt, 2=10pt, 3=12pt, 4=14pt, 5=18pt, 6=24pt, 7=36pt)
                size_map = {1: 8, 2: 10, 3: 12, 4: 14, 5: 18, 6: 24, 7: 36}
                font_size = size_map.get(size_int, 12)
            except ValueError:
                # Invalid size attribute, keep default
                pass
        # color attribute
        color_attr = elem.get('color')
        if color_attr:
            font_color = ColorParser.parse(color_attr)
    
    # Extract font information from style attribute
    style_attr = elem.get('style', '')
    if style_attr:
        # font-family
        font_family_match = re.search(r'font-family:\s*([^;]+)', style_attr)
        if font_family_match:
            extracted_font = font_family_match.group(1).strip().strip('"\'')
            font_family = extracted_font if extracted_font else None
        
        # font-size
        font_size_match = re.search(r'font-size:\s*([^;]+)', style_attr)
        if font_size_match:
            size_str = font_size_match.group(1).strip()
            # Base size for relative units (em): prefer current inherited size.
            font_size = _parse_font_size(size_str, base_size=parent_font_size)
        
        # color
        color_match = re.search(r'color:\s*([^;]+)', style_attr)
        if color_match:
            color_value = color_match.group(1).strip()
            parsed_color = ColorParser.parse(color_value)
            if parsed_color:
                font_color = parsed_color
        
        # font-weight (bold)
        font_weight_match = re.search(r'font-weight:\s*([^;]+)', style_attr)
        if font_weight_match:
            weight = font_weight_match.group(1).strip().lower()
            bold = weight in ['bold', 'bolder', '700', '800', '900']
        
        # font-style (italic)
        font_style_match = re.search(r'font-style:\s*([^;]+)', style_attr)
        if font_style_match:
            style = font_style_match.group(1).strip().lower()
            italic = style == 'italic' or style == 'oblique'
        
        # text-decoration (underline)
        text_decoration_match = re.search(r'text-decoration:\s*([^;]+)', style_attr)
        if text_decoration_match:
            decoration = text_decoration_match.group(1).strip().lower()
            underline = 'underline' in decoration
    
    # <b>, <strong> tags
    if elem.tag in ['b', 'strong']:
        bold = True
    
    # <i>, <em> tags
    if elem.tag in ['i', 'em']:
        italic = True
    
    # <u> tag
    if elem.tag == 'u':
        underline = True
    
    # If font family is not set (None or empty string), inherit parent's font family
    if not font_family:
        font_family = effective_parent_font_family or effective_default_font_family
    
    # If still None, use draw.io's default font (final fallback)
    if not font_family:
        from ..fonts import DRAWIO_DEFAULT_FONT_FAMILY
        font_family = DRAWIO_DEFAULT_FONT_FAMILY
    
    return TextRun(
        text=text,
        font_family=font_family,
        font_size=font_size,
        font_color=font_color,
        bold=bold,
        italic=italic,
        underline=underline
    )


def _parse_font_size(size_str: str, base_size: Optional[float] = None) -> Optional[float]:
    """
    Convert CSS font-size into the converter's internal font-size unit.

    Important:
        This project stores TextRun.font_size in the same unit as draw.io's style 'fontSize'
        (best-effort treated as "draw.io units"), and later converts it to PowerPoint points
        via scale_font_size_for_pptx(). Therefore, this function must NOT convert px->pt here,
        otherwise font sizes get scaled twice.
    """
    if not size_str:
        return None
    
    size_str = size_str.strip()
    
    # pt unit -> convert to draw.io units (assume 96 DPI: 1px = 0.75pt)
    pt_match = re.match(r'^(\d+(?:\.\d+)?)\s*pt$', size_str, re.IGNORECASE)
    if pt_match:
        pt_value = float(pt_match.group(1))
        # pt -> px-equivalent
        return pt_value / 0.75
    
    # px unit
    px_match = re.match(r'^(\d+(?:\.\d+)?)\s*px$', size_str, re.IGNORECASE)
    if px_match:
        return float(px_match.group(1))
    
    # em unit (relative to current font size)
    em_match = re.match(r'^(\d+(?:\.\d+)?)\s*em$', size_str, re.IGNORECASE)
    if em_match:
        em_value = float(em_match.group(1))
        effective_base = base_size if base_size is not None else 12.0
        return float(effective_base) * em_value
    
    # Numeric only (treat as draw.io units)
    try:
        return float(size_str)
    except ValueError:
        # Invalid numeric format, return None
        pass
    
    return None


def _extract_runs_from_text(text: str, default_font_color: RGBColor = None) -> List[TextRun]:
    """Extract runs from text (simple version)"""
    if not text:
        return []
    return [TextRun(text=text, font_color=default_font_color)]


def plain_text_to_paragraphs(text: str, default_font_color: RGBColor = None) -> List[TextParagraph]:
    """
    Convert plain text to paragraph list (split by newline)
    
    Args:
        text: Plain text
        default_font_color: Default font color
    
    Returns:
        List of paragraphs
    """
    if not text:
        return []
    
    # Split by newline
    lines = text.split('\n')
    paragraphs = []
    
    for line in lines:
        if line.strip():  # Skip empty lines
            runs = [TextRun(text=line, font_color=default_font_color)]
            paragraphs.append(TextParagraph(runs=runs))
    
    # Return one empty paragraph if empty
    if not paragraphs:
        paragraphs.append(TextParagraph(runs=[TextRun(text="", font_color=default_font_color)]))
    
    return paragraphs
