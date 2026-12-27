"""
Text of labels in HTML

HTML fragments → paragraph splitting, inline formatting → run splitting, bullet list processing
"""
import re
from dataclasses import replace
from typing import Dict, List, Optional, Tuple
from lxml import html as lxml_html
from ..media.image_utils import normalize_image_path
from ..model.intermediate import TextParagraph, TextRun
from ..fonts import DRAWIO_DEFAULT_FONT_FAMILY
from ..logger import get_logger
from .color import ColorParser
from .label_images import SPACE, read_image


# Elements that start and end a line, as in a browser.
BLOCK_TAGS = {
    "p", "div", "h1", "h2", "h3", "h4", "h5", "h6", "ul", "ol", "li", "dl", "dt", "dd",
    "table", "tr", "blockquote", "pre", "hr", "center", "address", "article", "aside", "details", "fieldset",
    "figcaption", "figure", "footer", "form", "header", "main", "nav", "section", "summary",
}

# What browsers do with the text of some elements
_ITALIC, _MONOSPACED = {"italic": True}, {"font_family": "Courier New"}
_TAG_FORMATS: Dict[str, dict] = {
    "th": {"bold": True}, "ins": {"underline": True}, "mark": {"background": "FFFF00", "font_color": "000000"},
    "cite": _ITALIC, "dfn": _ITALIC, "var": _ITALIC, "address": _ITALIC,
    "code": _MONOSPACED, "kbd": _MONOSPACED, "samp": _MONOSPACED, "tt": _MONOSPACED, "pre": _MONOSPACED,
}
# Relative to the text around them
_TAG_SCALES = {"small": 1 / 1.2, "big": 1.2}

# Heading sizes relative to the label font size (HTML defaults).
_HEADING_SCALE = {"h1": 2.00, "h2": 1.50, "h3": 1.17, "h4": 1.00, "h5": 0.83, "h6": 0.67}

# Margins above and below blocks in browsers, relative to the font size
_MARGINS = {
    "p": 1.0, "h1": 0.67, "h2": 0.83, "h3": 1.0, "h4": 1.33, "h5": 1.67, "h6": 2.33, "ul": 1.0, "ol": 1.0, "dl": 1.0,
    "blockquote": 1.0, "pre": 1.0, "figure": 1.0,
}

# Position of superscript and subscript in percent of the font size (PowerPoint defaults).
_BASELINES = {"sup": 30, "sub": -25}

# Font size of labels without one, line height of draw.io relative to the font size, and indent of some blocks (px)
_DEFAULT_FONT_SIZE = 12.0
_LINE_HEIGHT = 1.2
_INDENTS = {"blockquote": 40.0, "figure": 40.0, "dd": 40.0}

# Whitespace that HTML collapses. A non-breaking space is not part of it.
_COLLAPSIBLE_SPACE = re.compile(r"[ \t\r\n\f]+")


ALIGNMENTS = {"left": "left", "start": "left", "center": "center", "right": "right", "end": "right", "justify": "justify"}

_LIST_STYLES = {
    "disc": "bullet", "circle": "circle", "square": "square", "none": None, "decimal": "number", "1": "number",
    "a": "lower-alpha", "A": "upper-alpha", "i": "lower-roman", "I": "upper-roman",
    "lower-alpha": "lower-alpha", "lower-latin": "lower-alpha", "upper-alpha": "upper-alpha",
    "upper-latin": "upper-alpha", "lower-roman": "lower-roman", "upper-roman": "upper-roman",
}

# Color of a rule in browsers
_RULE_COLOR = "808080"

_LENGTH = re.compile(r"(-?\d*\.?\d+)(px|pt|em|rem|%)?")


def parse_css(text: str) -> Dict[str, str]:
    entries = (part.split(":", 1) for part in text.split(";") if ":" in part)
    return {name.strip().lower(): value.replace("!important", "").strip() for name, value in entries}


def parse_length(text: Optional[str], font_size: float) -> Optional[float]:
    """A CSS length in px, or None if there is none."""
    match = _LENGTH.fullmatch((text or "").strip().lower())
    if not match or match.group(2) == "%":
        return None
    return float(match.group(1)) * {"pt": 4 / 3, "em": font_size, "rem": 16.0}.get(match.group(2), 1.0)


def get_margin(css: Dict[str, str], side: str, font_size: float) -> Optional[float]:
    """The margin at a side (top, right, bottom or left), or None if it is not set."""
    values = css.get("margin", "").split()
    if values:
        index = ("top", "right", "bottom", "left").index(side)
        # Browsers use the opposite side, or the first one, for what is left out
        values = values[index] if index < len(values) else values[index - 2 if index - 2 in range(len(values)) else 0]
    own = parse_length(css.get(f"margin-{side}"), font_size)
    return own if own is not None else parse_length(values or None, font_size)


def get_block_margin(tag: str, css: Dict[str, str], side: str, font_size: float) -> float:
    """The margin above or below a block, which some of them have without CSS (px)."""
    margin = get_margin(css, side, font_size)
    return _MARGINS.get(tag, 0.0) * font_size if margin is None else margin


def get_line_spacing(text: Optional[str], font_size: float) -> Optional[float]:
    """The CSS line height, relative to the one that draw.io uses."""
    match = _LENGTH.fullmatch((text or "").strip().lower())
    if not match or float(match.group(1)) <= 0:
        return None
    value, unit = float(match.group(1)), match.group(2)
    if unit == "%":
        value /= 100
    elif unit in ("px", "pt", "rem"):
        value = parse_length(text, font_size) / font_size
    return value / _LINE_HEIGHT


class ParagraphBuilder:
    """Collects the text of an HTML fragment line by line, in document order."""

    def __init__(self, base: TextRun, block: Optional[TextParagraph] = None):
        self.base = base
        self._block = block or TextParagraph()  # The format of new paragraphs
        self._case: Optional[str] = None  # text-transform
        self._keeps_space = False
        self._space_before = 0.0
        self.paragraphs: List[TextParagraph] = []
        self._runs: List[TextRun] = []
        self._lists: List[dict] = []  # Open <ul> and <ol> elements, outermost first
        self._bullet: Optional[dict] = None  # Bullet of a list item without text yet

    def add_text(self, text: Optional[str], style: TextRun) -> None:
        text = text or ""
        if not self._keeps_space:
            text = _COLLAPSIBLE_SPACE.sub(" ", text)
            if not self._runs or self._runs[-1].text.endswith(" "):
                text = text.lstrip(" ")
        if self._case == "uppercase":
            text = text.upper()
        elif self._case == "lowercase":
            text = text.lower()
        elif self._case == "capitalize":
            text = re.sub(r"(^|\s)(\S)", lambda match: match.group(1) + match.group(2).upper(), text)
        if text:
            self._runs.append(replace(style, text=text))

    def add_image(self, elem, css: Dict[str, str], style: TextRun, font_size: float) -> None:
        source = (elem.get("src") or "").strip()
        display = css.get("display")
        if not source or display == "none":
            return
        width, height = (
            parse_length(css.get(name), font_size) or parse_length(elem.get(name), font_size) or None
            for name in ("width", "height")
        )
        if display == "block":
            self.end_line()
        align = (css.get("vertical-align") or elem.get("align") or "").lower()
        image = read_image(normalize_image_path(source), width, height, align, font_size)
        self._runs.append(replace(style, text=SPACE, image=image))
        if display == "block":
            self.end_line()

    def end_line(self, keep_empty: bool = False) -> None:
        if self._runs:
            self._runs[-1].text = self._runs[-1].text.rstrip(" ")
        runs = [run for run in self._runs if run.text]
        self._runs = []
        if runs or keep_empty:
            paragraph = replace(
                self._block,
                runs=runs or [replace(self.base, text="")],
                list_level=len(self._lists),
            )
            if self._bullet:
                paragraph.bullet_style = self._bullet["style"]
                paragraph.bullet_number = self._bullet["number"]
                self._bullet = None
            self._append(paragraph)

    def _append(self, paragraph: TextParagraph) -> None:
        # Browsers use only the larger one of two margins that meet
        margin = (self.paragraphs[-1].space_after_pt or 0.0) if self.paragraphs else 0.0
        paragraph.space_before_pt = max(self._space_before - margin, 0.0)
        self._space_before = 0.0
        self.paragraphs.append(paragraph)

    def _read_block(self, elem, css: Dict[str, str], font_size: float) -> TextParagraph:
        """The format of the paragraphs in a block, which inherits the one around it."""
        block, tag = replace(self._block), elem.tag
        align = (css.get("text-align") or elem.get("align") or ("center" if tag == "center" else "")).lower()
        block.align = ALIGNMENTS.get(align, block.align)
        block.line_spacing = get_line_spacing(css.get("line-height"), font_size) or block.line_spacing
        if tag not in ("ul", "ol", "li"):
            margin = get_margin(css, "left", font_size)
            if margin is None:
                margin = _INDENTS.get(tag, 0.0)
                if block.align == "center" and tag != "dd":
                    margin = 0.0  # There is as much space on the right
            block.indent = max(block.indent + margin + (parse_length(css.get("padding-left"), font_size) or 0.0), 0.0)
        return block

    def _start_item(self, elem, css: Dict[str, str]) -> None:
        current = self._lists[-1]
        value = elem.get("value") or ""
        current["number"] = int(value) if value.isdigit() else current["number"] + 1
        style = css.get("list-style-type") or css.get("list-style")
        self._bullet = {**current, "style": _LIST_STYLES.get(style, current["style"])}

    def _start_list(self, elem, css: Dict[str, str]) -> None:
        if elem.tag == "ol":
            default = "number"
        else:
            default = ("bullet", "circle", "square")[min(len(self._lists), 2)]
        style = css.get("list-style-type") or css.get("list-style") or elem.get("type")
        start = elem.get("start") or ""
        self._lists.append({
            "style": _LIST_STYLES.get(style, default), "number": int(start) - 1 if start.isdigit() else 0,
        })

    def read_style(self, elem, parent: TextRun) -> Tuple[TextRun, Dict[str, str], float]:
        """The format of an element, which inherits the one of its parent, with its CSS and font size (px)."""
        tag = elem.tag
        parent = replace(parent, **_TAG_FORMATS.get(tag, {}))
        if tag in _TAG_SCALES:
            parent.font_size = (parent.font_size or self.base.font_size or _DEFAULT_FONT_SIZE) * _TAG_SCALES[tag]
        style = _create_run_from_element(
            elem, "", parent.font_color, parent.font_family, parent.font_size, parent.font_color,
            parent.bold, parent.italic, parent.underline, self.base.font_family,
        )
        decoration = elem.get("style", "").lower().replace(" ", "")
        style.strike = parent.strike or tag in ("s", "strike", "del") or "line-through" in decoration
        style.link = elem.get("href") if tag == "a" else parent.link
        style.baseline = _BASELINES.get(tag, parent.baseline)
        css = parse_css(elem.get("style", ""))
        if tag in _HEADING_SCALE:
            style.bold = True
            if "font-size" not in css:
                style.font_size = float(self.base.font_size or _DEFAULT_FONT_SIZE) * _HEADING_SCALE[tag]
        font_size = style.font_size or self.base.font_size or _DEFAULT_FONT_SIZE
        spacing = parse_length(css.get("letter-spacing"), font_size)
        style.letter_spacing = 0.0 if css.get("letter-spacing") == "normal" else (
            parent.letter_spacing if spacing is None else spacing
        )
        style.background = (
            ColorParser.parse(css.get("background-color") or css.get("background")) or parent.background
        )
        return style, css, font_size

    def walk(self, elem, parent: TextRun) -> None:
        """Add the content of an element, which inherits the style of its parent."""
        tag = elem.tag
        style, css, font_size = self.read_style(elem, parent)
        if tag == "img":
            self.add_image(elem, css, style, font_size)
            return

        outer = self._block, self._case, self._keeps_space
        self._case = css.get("text-transform", self._case)
        space = css.get("white-space", "pre" if tag == "pre" else "").lower()
        if space:
            self._keeps_space = space in ("pre", "pre-wrap", "break-spaces")
        # Lists in lists have no margins
        margins = [
            0.0 if tag in ("ul", "ol") and self._lists else get_block_margin(tag, css, side, font_size) * 0.75
            for side in ("top", "bottom")
        ]
        if tag in BLOCK_TAGS:
            self.end_line()
            self._block = self._read_block(elem, css, font_size)
            self._space_before = max(self._space_before, margins[0])
        if tag == "hr":
            run = replace(self.base, text="", font_color=_RULE_COLOR)
            self._append(replace(self._block, runs=[run], align="left", rule=True))
        elif tag in ("ul", "ol"):
            self._start_list(elem, css)
        elif tag == "li" and self._lists:
            self._start_item(elem, css)
        if tag == "q":
            self.add_text("\u201c", style)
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
        if tag == "q":
            self.add_text("\u201d", style)
        if tag in BLOCK_TAGS:
            self.end_line()
            if margins[1] and self.paragraphs:
                self.paragraphs[-1].space_after_pt = max(self.paragraphs[-1].space_after_pt or 0.0, margins[1])
        if tag in ("ul", "ol"):
            self._lists.pop()
            self._bullet = None
        self._block, self._case, self._keeps_space = outer


def html_to_paragraphs(html_text: str, default_font_color: str = None,
                       default_font_family: Optional[str] = None,
                       default_font_size: Optional[float] = None,
                       align: str = "center") -> List[TextParagraph]:
    """
    Convert HTML fragment to paragraph list
    
    Args:
        html_text: HTML text
        default_font_color: Default font color
        default_font_family: Default font family
        default_font_size: Default font size
        align: Alignment of what HTML does not align
    
    Returns:
        List of paragraphs, one for each line that a browser would show (before wrapping)
    """
    if not html_text:
        return []
    
    base = TextRun(text=html_text, font_color=default_font_color,
                   font_family=default_font_family, font_size=default_font_size)
    try:
        builder = ParagraphBuilder(base, TextParagraph(align=align))
        builder.walk(lxml_html.fromstring(f"<div>{html_text}</div>"), base)
        return builder.paragraphs
    except Exception as e:
        # Process as plain text if parsing fails
        get_logger().debug(f"Failed to parse HTML text, falling back to plain text: {e}")
        return [TextParagraph(runs=[base], align=align)]


def _create_run_from_element(elem, text: str, default_font_color: str = None,
                             parent_font_family: Optional[str] = None,
                             parent_font_size: Optional[float] = None,
                             parent_font_color: Optional[str] = None,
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
        color_match = re.search(r'(?<![\w-])color:\s*([^;]+)', style_attr)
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
