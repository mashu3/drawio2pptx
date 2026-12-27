"""
Reads the labels of draw.io cells, which are plain text or HTML.
"""
import html as html_module
import math
import re
from dataclasses import replace
from typing import List, Optional, Tuple

from lxml import etree as ET
from lxml import html as lxml_html

from ..data.shapes import style_number
from ..formula.size import measure
from ..fonts import DRAWIO_DEFAULT_FONT_FAMILY
from ..logger import ConversionLogger
from ..model.intermediate import Label, TextParagraph, TextRun
from .formulas import read_formulas
from .html_tables import Area, lay_out_html
from .html_text import collapse_space, drop_hidden, html_to_paragraphs
from .label_images import place_images, reserve_space
from .style import StyleExtractor

# Tables, margins on the right, borders, and space within blocks
_NEEDS_LAYOUT = re.compile(
    r"<table|margin-right\s*:\s*[1-9.]|margin\s*:\s*[^\s;\"']+\s+[1-9.]"
    r"|<(?:div|p)\s[^>]*\bborder(?:-top|-right|-bottom|-left)?(?:-style)?\s*:\s*(?!none|hidden|0|initial|unset|medium)"
    r"|<(?:div|p)\s[^>]*\bpadding(?:-top|-right|-bottom|-left)?\s*:[^;\"']*[1-9]",
    re.IGNORECASE,
)
# A letter of a script that is written from left to right or, for Hebrew and Arabic, from right to left
_LETTER = re.compile("[A-Za-z\u0590-\u08ff]")


def estimate_text_size(paragraphs: List[TextParagraph]) -> Tuple[float, float]:
    """Estimate text box size (px) from text content and font size."""
    if not paragraphs:
        return (10.0, 10.0)

    lines: List[str] = []
    runs = [run for para in paragraphs for run in para.runs]
    font_size = next((run.font_size for run in runs if run.font_size and not run.image), None)
    if font_size is None:
        font_size = next((run.font_size for run in runs if run.font_size), 12.0)
    em = float(font_size)
    extra_lines = 0.0
    for para in paragraphs:
        text, height = "", 1.0
        for run in para.runs:
            if run.image:
                size = (run.image.w / em, (para.line_height or run.font_size * 1.2) * 1.4 / 1.2 / em)
            elif run.formula:
                size = measure(run.formula)
            else:
                text += run.text
                continue
            text, height = text + "x" * math.ceil(size[0] / 0.6), max(height, size[1] / 1.4)
        extra_lines += height - 1
        if text:
            lines.extend(text.splitlines() or [text])

    if not lines:
        lines = [""]

    max_len = max(len(line) for line in lines)
    avg_char_px = float(font_size) * 0.6
    padding = float(font_size) * 0.6
    width = max(max_len * avg_char_px + padding, float(font_size) * 1.5)
    height = max((len(lines) + extra_lines) * float(font_size) * 1.4, float(font_size) * 1.2)
    return (width, height)


def get_direction(name: str, source: str) -> str:
    """The direction of a text for the value of textDirection. "auto" goes by the first letter, even in a tag."""
    if name == "auto":
        letter = _LETTER.search(source)
        return "rtl" if letter and letter.group() > "z" else "ltr"
    return name if name in ("rtl", "vertical-rl", "vertical-lr") else "ltr"


def _apply_defaults(paragraphs: List[TextParagraph], base: TextRun) -> List[TextParagraph]:
    """Use the format of a cell for what its HTML does not set."""
    for run in (run for paragraph in paragraphs for run in paragraph.runs):
        run.font_family = run.font_family or base.font_family
        run.font_size = base.font_size if run.font_size is None else run.font_size
        run.font_color = run.font_color or base.font_color
        run.bold = run.bold or base.bold
        run.italic = run.italic or base.italic
        run.underline = run.underline or base.underline
        run.strike = run.strike or base.strike
    return paragraphs


class TextReader:
    """Turns labels into paragraphs."""

    def __init__(self, style_extractor: StyleExtractor, logger: Optional[ConversionLogger] = None):
        self.style_extractor = style_extractor
        self.logger = logger

    def extract_text(self, text_raw: str, font_color: Optional[str], style_str: str) -> List[TextParagraph]:
        """Convert the label of a cell to paragraphs."""
        base, text, align = self._read_label(text_raw, font_color, style_str)
        paragraphs: List[TextParagraph] = []
        if self._is_html(style_str) and re.search("[<&]", text):
            try:
                paragraphs = self._extract_text_from_html(self._parse_html(text, style_str), base, align)
                if not paragraphs:
                    text = self._parse_html(text, style_str).text_content().strip()
            except Exception as e:
                if self.logger:
                    self.logger.debug(f"Failed to parse HTML text: {e}")
        if not paragraphs and text:
            # One paragraph per line: PowerPoint ignores new line characters inside a run
            lines = text.split("\n") if self._breaks_lines(style_str) else [text]
            paragraphs = [
                TextParagraph(runs=[replace(base, text=collapse_space(line).strip(" "))], align=align) for line in lines
            ]
        return self._finish(paragraphs)

    def _finish(self, paragraphs: List[TextParagraph]) -> List[TextParagraph]:
        paragraphs = read_formulas(paragraphs, self.style_extractor.color_parser.parse)
        reserve_space(paragraphs)
        return paragraphs

    def _read_label(self, text_raw: str, font_color: Optional[str], style_str: str) -> Tuple[TextRun, str, str]:
        """The format of a label, its text or HTML, and its alignment."""
        extractor = self.style_extractor
        flags = extractor._parse_font_style(extractor.extract_style_value(style_str, "fontStyle"))
        base = TextRun(
            text="",
            font_family=extractor.extract_style_value(style_str, "fontFamily") or DRAWIO_DEFAULT_FONT_FAMILY,
            font_size=extractor.extract_style_float(style_str, "fontSize"),
            font_color=font_color,
            **flags,
        )

        if extractor.extract_style_value(style_str, "noLabel") == "1":
            text_raw = ""
        text = text_raw.replace("\r\n", "\n")

        align = (extractor.extract_style_value(style_str, "align") or "").lower()
        return base, text, align if align in ("left", "right") else "center"

    def _is_html(self, style_str: str) -> bool:
        """Labels without html=1 are plain text, in which tags and entities stay as typed."""
        return self.style_extractor.extract_style_value(style_str, "html") == "1"

    def _breaks_lines(self, style_str: str) -> bool:
        """draw.io shows new lines in HTML labels as line breaks unless nl2Br=0."""
        return not self._is_html(style_str) or self.style_extractor.extract_style_value(style_str, "nl2Br") != "0"

    def _parse_html(self, text: str, style_str: str) -> ET.Element:
        if not self._is_html(style_str):
            text = html_module.escape(text, quote=False)
        if self._breaks_lines(style_str):
            text = text.replace("\n", "<br>")
        root = lxml_html.fromstring(f"<div>{text}</div>")
        drop_hidden(root)
        return root

    def place_html(self, label: Label, cell: ET.Element, font_color: Optional[str]) -> List[Label]:
        """
        Return the texts of a label in HTML that is more than lines of text, or nothing if there are only lines.

        Args:
            label: The label as a single text, which is where the texts go
        """
        style_str = cell.get("style", "")
        base, text, align = self._read_label(cell.get("value", ""), font_color, style_str)
        values = self.style_extractor.extract_style_values(style_str)
        is_vertical = label.direction.startswith("vertical")
        # Other text gets a box of its size only if its lines run from left to right
        needs_box = (label.border or not label.w) and (label.vertical or is_vertical)
        if not (self._is_html(style_str) and _NEEDS_LAYOUT.search(text)) and not needs_box:
            return []
        overflow = values.get("overflow")
        top, left, bottom, right = label.insets
        w, h = label.w - left - right, label.h - top - bottom

        def finish(paragraphs: List[TextParagraph]) -> List[TextParagraph]:
            paragraphs = self._finish(_apply_defaults(paragraphs, base))
            for run in (run for paragraph in paragraphs for run in paragraph.runs if is_vertical):
                run.image = None
            return paragraphs

        try:
            texts = lay_out_html(
                self._parse_html(text, style_str),
                replace(base, bold=False, italic=False, underline=False, strike=False),
                Area(
                    # The label of a connector is on a point
                    max(w, 1.0) if label.w else w, max(h, 1.0) if label.h else h, align, label.vertical_align,
                    bool(label.w) and self.style_extractor.extract_word_wrap(style_str),
                    overflow in ("fill", "width"), overflow == "fill", label.direction, label.vertical,
                    label.background, (label.border_width, label.border, None) if label.border else None,
                ), finish,
            )
        except Exception as e:
            if self.logger:
                self.logger.debug(f"Failed to place the content of a label: {e}")
            return []
        for item in texts:
            item.x, item.y = item.x + label.x + left, item.y + label.y + top
            item.opacity, item.shadow = label.opacity, label.shadow
        return [place_images(item) for item in texts]

    def format_label(self, label: Label, cell: ET.Element) -> None:
        """Set what applies to the whole text of a cell."""
        style_str = cell.get("style", "")
        values = self.style_extractor.extract_style_values(style_str)
        label.border = self.style_extractor.color_parser.parse(values.get("labelBorderColor"))
        if label.border:
            label.border_width = max(style_number(values, "labelBorderWidth", 1.0), 0.0)
        label.opacity = min(max(style_number(values, "textOpacity", 100.0) / 100, 0.0), 1.0)
        if values.get("textShadow") == "1":
            label.shadow = self.style_extractor.read_shadow(style_str)
        label.direction = get_direction(values.get("textDirection", ""), cell.get("value", ""))
        if label.direction.startswith("vertical") and values.get("html") != "1":
            label.direction = "ltr"  # as in draw.io
        if label.direction.startswith("vertical"):
            for run in (run for paragraph in label.paragraphs for run in paragraph.runs):
                run.image = None
        label.paragraphs = place_images(label).paragraphs

    @staticmethod
    def _extract_text_from_html(root: ET.Element, base: TextRun, align: str) -> List[TextParagraph]:
        """Convert the content of an element. What HTML does not set comes from the style of the cell."""
        html_text = lxml_html.tostring(root, encoding="unicode", method="html")
        if html_text.startswith("<div>") and html_text.endswith("</div>"):
            html_text = html_text[5:-6]
        paragraphs = html_to_paragraphs(html_text, base.font_color, base.font_family, base.font_size, align)
        return _apply_defaults(paragraphs, base)
