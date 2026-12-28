"""
Text of labels in HTML

HTML fragments → paragraph splitting, inline formatting → run splitting, bullet list processing
"""
import re
from dataclasses import replace
from typing import Dict, List, Optional, Tuple, Union
from lxml import etree as ET
from lxml import html as lxml_html
from ..media.image_utils import normalize_image_path
from ..model.intermediate import TextParagraph, TextRun
from ..fonts import DRAWIO_DEFAULT_FONT_FAMILY
from ..logger import get_logger
from ..numbers import parse_count
from ..untrusted import clean_text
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
    "th": {"bold": True}, "b": {"bold": True}, "strong": {"bold": True}, "i": _ITALIC, "em": _ITALIC,
    "mark": {"background": "FFFF00", "font_color": "000000"},
    "cite": _ITALIC, "dfn": _ITALIC, "var": _ITALIC, "address": _ITALIC,
    "code": _MONOSPACED, "kbd": _MONOSPACED, "samp": _MONOSPACED, "tt": _MONOSPACED, "pre": _MONOSPACED,
}
# Lines that also run through the elements in these
_DECORATIONS = {"underline": ("u", "ins"), "line-through": ("s", "strike", "del")}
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
_LIST_INDENT = 40.0  # Of each level of a list, unless it has a padding
_INDENTS = {"blockquote": 40.0, "figure": 40.0, "dd": 40.0}

# Sizes of <font size="1"> to <font size="7">, and CSS names of sizes (px)
_FONT_SIZES = (10.0, 13.0, 16.0, 18.0, 24.0, 32.0, 48.0)
_NAMED_SIZES = {
    "xx-small": 9.0, "x-small": 10.0, "small": 13.0, "medium": 16.0, "large": 18.0, "x-large": 24.0, "xx-large": 32.0,
    "xxx-large": 48.0,
}
_RELATIVE_SIZES = {"smaller": 1 / 1.2, "larger": 1.2}
_FONT_SIZE = re.compile(r"((?:\d+(?:\.\d+)?|\.\d+))\s*(px|pt|em|rem|%)?")

# Elements that browsers do not show
_HIDDEN_TAGS = ("style", "script", "title", "head", "template", "noscript")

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

_FONT_TAG_SIZE = re.compile(r"\s*([+-]?)(\d+)")
_MAX_LENGTH = 1e6  # px
_LENGTH = re.compile(r"(-?(?:\d+(?:\.\d+)?|\.\d+))(px|pt|em|rem|%)?")


def parse_css(text: str) -> Dict[str, str]:
    entries = (part.split(":", 1) for part in text.split(";") if ":" in part)
    return {name.strip().lower(): value.replace("!important", "").strip() for name, value in entries}


def collapse_space(text: str) -> str:
    """Replace each piece of whitespace by a single space, as browsers do."""
    return _COLLAPSIBLE_SPACE.sub(" ", text)


def _blank(text: Optional[str]) -> Optional[str]:
    """Spaces instead of letters, which are about twice as wide."""
    return text and re.sub(r"\S", "\u00a0\u00a0", text)


_TABLE_PARTS = ("caption", "col", "colgroup", "tbody", "td", "tfoot", "th", "thead", "tr")


# Tags that do not end match too, up to the end of the text, because trying again behind each "<" would be slow
# The second kind, such as "</<b>", is a comment for browsers
_TAG = re.compile(
    r"""</?([a-z][^\s/>]*)(?:"[^"]*(?:"|$)|'[^']*(?:'|$)|[^"'>])*(?:>|$)|</[^a-z>][^>]*(?:>|$)""", re.IGNORECASE
)
_TABLE_ROWS = ("table", "tbody", "tfoot", "thead", "tr")


def _add_missing_rows(table) -> None:
    """Put cells that are in no row into one, as browsers do."""
    for part in [table, *table.iter("tbody", "tfoot", "thead")]:
        row = None
        for child in list(part):
            if child.tag not in ("td", "th"):
                row = None
                continue
            if row is None:
                row = lxml_html.Element("tr")
                child.addprevious(row)
            row.append(child)


def _move_out_of_table(table) -> None:
    """Put what is between the cells of a table in front of it, as browsers do."""
    def move_text(text: Optional[str]) -> Optional[str]:
        """Move a text, and return what stays."""
        if not text or not text.strip(" \t\n\f\r"):
            return text
        before = table.getprevious()
        if before is None:
            table.getparent().text = (table.getparent().text or "") + text
        else:
            before.tail = (before.tail or "") + text
        return None

    def visit(part) -> None:
        part.text = move_text(part.text)
        for child in list(part):
            if not isinstance(child.tag, str) or child.tag in _TABLE_PARTS or child.tag in _HIDDEN_TAGS:
                if child.tag in _TABLE_ROWS:
                    visit(child)
                child.tail = move_text(child.tail)
            else:
                table.addprevious(child)  # With the text after it

    visit(table)


def parse_html(text: str):
    """Parse a label into a <div>, without what browsers do not show."""
    # Parts of tables without a table would end the format of the text before them
    ignored = () if "<table" in text.lower() else _TABLE_PARTS
    text = _TAG.sub(lambda tag: tag.group() if tag.group(1) and tag.group(1).lower() not in ignored else "", text)
    root = lxml_html.fromstring(f"<div>{text}</div>")
    for comment in list(root.iter(ET.Comment)):
        comment.drop_tree()
    for elem in [elem for elem in root.iter(*_TABLE_PARTS) if next(elem.iterancestors("table"), None) is None]:
        elem.drop_tag()  # Browsers only know them in tables
    for table in list(root.iter("table")):
        _move_out_of_table(table)
        _add_missing_rows(table)
    drop_hidden(root)
    return root


def drop_hidden(root) -> None:
    """Remove what browsers do not show, and leave space where they do."""
    for elem in [elem for elem in root.iter() if isinstance(elem.tag, str)]:
        css = parse_css(elem.get("style", ""))
        if elem is not root and (
            elem.tag in _HIDDEN_TAGS or css.get("display") == "none" or _parse_font_size(css.get("font-size")) == 0
        ):
            elem.drop_tree()
        elif css.get("visibility") == "hidden":
            elem.text = _blank(elem.text)
            for child in elem.iterdescendants():
                child.text, child.tail = _blank(child.text), _blank(child.tail)


def parse_length(text: Optional[str], font_size: float) -> Optional[float]:
    """A CSS length in px, or None if there is none."""
    match = _LENGTH.fullmatch((text or "").strip().lower())
    if not match or match.group(2) == "%":
        return None
    length = float(match.group(1)) * {"pt": 4 / 3, "em": font_size, "rem": 16.0}.get(match.group(2), 1.0)
    return min(max(length, -_MAX_LENGTH), _MAX_LENGTH)


def get_margin(css: Dict[str, str], side: str, font_size: float, name: str = "margin") -> Optional[float]:
    """The margin or padding at a side (top, right, bottom or left), or None if it is not set."""
    values = css.get(name, "").split()
    if values:
        index = ("top", "right", "bottom", "left").index(side)
        # Browsers use the opposite side, or the first one, for what is left out
        values = values[index] if index < len(values) else values[index - 2 if index - 2 in range(len(values)) else 0]
    own = parse_length(css.get(f"{name}-{side}"), font_size)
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
    value, unit = min(float(match.group(1)), _MAX_LENGTH), match.group(2)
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
            text = collapse_space(text)
            if not self._runs or self._runs[-1].text.endswith(" "):
                text = text.lstrip(" ")
        text = clean_text(text)  # Some versions of libxml2 have done so already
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
        if not source:
            return
        # Browsers ignore negative sizes
        width, height = (
            next((size for size in (parse_length(text, font_size) for text in texts) if size and size > 0), None)
            for texts in ((css.get(name), elem.get(name)) for name in ("width", "height"))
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
        if tag in ("ul", "ol"):
            padding = get_margin(css, "left", font_size, "padding")
            block.indent += (get_margin(css, "left", font_size) or 0.0) + (
                0.0 if padding is None else padding - _LIST_INDENT
            )
        elif tag != "li":
            margin = get_margin(css, "left", font_size)
            if margin is None:
                margin = _INDENTS.get(tag, 0.0)
                if block.align == "center" and tag != "dd":
                    margin = 0.0  # There is as much space on the right
            padding = parse_length(css.get("padding-left"), font_size) or 0.0
            block.indent = max(block.indent + margin + padding, -_LIST_INDENT * len(self._lists))
        return block

    def _start_item(self, elem, css: Dict[str, str]) -> None:
        current = self._lists[-1]
        number = parse_count(elem.get("value"))
        current["number"] = current["number"] + 1 if number is None else number
        style = css.get("list-style-type") or css.get("list-style")
        self._bullet = {**current, "style": _LIST_STYLES.get(style, current["style"])}

    def _start_list(self, elem, css: Dict[str, str]) -> None:
        if elem.tag == "ol":
            default = "number"
        else:
            default = ("bullet", "circle", "square")[min(len(self._lists), 2)]
        style = css.get("list-style-type") or css.get("list-style") or elem.get("type")
        start = parse_count(elem.get("start"))
        self._lists.append({
            "style": _LIST_STYLES.get(style, default), "number": 0 if start is None else start - 1,
        })

    def read_style(self, elem, parent: TextRun) -> Tuple[TextRun, Dict[str, str], float]:
        """The format of an element, which inherits the one of its parent, with its CSS and font size (px)."""
        tag = elem.tag
        css = parse_css(elem.get("style", ""))
        style = replace(parent, text="", **_TAG_FORMATS.get(tag, {}))
        style.font_family = style.font_family or self.base.font_family or DRAWIO_DEFAULT_FONT_FAMILY
        outer_size = parent.font_size or self.base.font_size or _DEFAULT_FONT_SIZE
        if tag in _TAG_SCALES:
            style.font_size = outer_size * _TAG_SCALES[tag]
        elif tag in _HEADING_SCALE:
            style.bold = True
            style.font_size = float(self.base.font_size or _DEFAULT_FONT_SIZE) * _HEADING_SCALE[tag]
        elif tag == "font":
            style.font_family = elem.get("face") or style.font_family
            size = _FONT_TAG_SIZE.match(elem.get("size") or "")
            if size:
                number = int(size.group(2)[:9])
                number = {"+": 3 + number, "-": 3 - number}.get(size.group(1), number)
                style.font_size = _FONT_SIZES[min(max(number, 1), 7) - 1]
            if elem.get("color"):
                style.font_color = ColorParser.parse(elem.get("color"))
        style.font_family = css.get("font-family", "").strip("\"'") or style.font_family
        style.font_size = _parse_font_size(css.get("font-size"), outer_size) or style.font_size
        style.font_color = ColorParser.parse(css.get("color")) or style.font_color
        weight = css.get("font-weight", "").lower()
        number = parse_count(weight)
        if weight in ("bold", "bolder", "normal", "lighter") or number is not None:
            style.bold = weight.startswith("bold") or (number or 0) >= 600
        slant = css.get("font-style", "").lower()
        if slant in ("italic", "normal") or slant.startswith("oblique"):
            style.italic = slant != "normal"
        lines = (css.get("text-decoration") or css.get("text-decoration-line") or "").lower()
        underline, strike = (
            name in lines if lines else tag in tags for name, tags in _DECORATIONS.items()
        )
        style.underline, style.strike = parent.underline or underline, parent.strike or strike
        style.link = elem.get("href") if tag == "a" else parent.link
        style.baseline = _BASELINES.get(tag, parent.baseline)
        font_size = style.font_size or self.base.font_size or _DEFAULT_FONT_SIZE
        spacing = parse_length(css.get("letter-spacing"), font_size)
        style.letter_spacing = 0.0 if css.get("letter-spacing") == "normal" else (
            parent.letter_spacing if spacing is None else spacing
        )
        style.background = (
            ColorParser.parse(css.get("background-color") or css.get("background")) or style.background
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


def html_to_paragraphs(html_text: Union[str, ET._Element], default_font_color: str = None,
                       default_font_family: Optional[str] = None,
                       default_font_size: Optional[float] = None,
                       align: str = "center") -> List[TextParagraph]:
    """
    Convert HTML fragment to paragraph list
    
    Args:
        html_text: HTML text, or an element with it that parse_html returned
        default_font_color: Default font color
        default_font_family: Default font family
        default_font_size: Default font size
        align: Alignment of what HTML does not align
    
    Returns:
        List of paragraphs, one for each line that a browser would show (before wrapping)
    """
    is_text = isinstance(html_text, str)
    if html_text is None or not (html_text if is_text else html_text.text or len(html_text)):
        return []
    
    base = TextRun(text=html_text if is_text else html_text.text_content(), font_color=default_font_color,
                   font_family=default_font_family, font_size=default_font_size)
    try:
        builder = ParagraphBuilder(base, TextParagraph(align=align))
        builder.walk(parse_html(html_text) if is_text else html_text, base)
        return builder.paragraphs
    except Exception as e:
        # Process as plain text if parsing fails
        get_logger().debug(f"Failed to parse HTML text, falling back to plain text: {e}")
        return [TextParagraph(runs=[base], align=align)]


def _parse_font_size(size_str: Optional[str], base_size: Optional[float] = None) -> Optional[float]:
    """
    Convert a CSS font size to px, the unit of fontSize in draw.io styles, or return None if it is unknown.

    base_size is the size of the text around it, which em, % and some names count from.
    """
    text = (size_str or "").strip().lower()
    base = _DEFAULT_FONT_SIZE if base_size is None else base_size
    if text in _NAMED_SIZES:
        return _NAMED_SIZES[text]
    if text in _RELATIVE_SIZES:
        return base * _RELATIVE_SIZES[text]
    match = _FONT_SIZE.fullmatch(text)
    if not match:
        return None
    size = float(match.group(1)) * {"pt": 4 / 3, "em": base, "%": base / 100, "rem": 16.0}.get(match.group(2), 1.0)
    return min(size, _MAX_LENGTH)
