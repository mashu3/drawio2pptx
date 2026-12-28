"""
Writes labels into the text frames of PowerPoint.
"""
from dataclasses import replace
from typing import Optional

from lxml import etree as ET
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.opc.constants import RELATIONSHIP_TYPE
from pptx.util import Pt

from ..config import ConversionConfig
from ..formula.mathml import is_block
from ..fonts import DRAWIO_DEFAULT_FONT_FAMILY, char_width, east_asian_font, replace_font
from ..geom.units import PT_PER_PX, px_to_emu, scale_font_size_for_pptx
from ..model.intermediate import Label, TextParagraph, TextRun
from ..untrusted import clean_text
from .formulas import write_formula
from .text_area import Insets
from .xml import a, add_color, add_shadow

# PowerPoint cannot open files with larger ones
_MAX_FONT_SIZE_PT = 4000.0
_MAX_SPACE_PT = 1584.0  # Between lines
_MAX_LINE_SPACING = 132.0
_MAX_INDENT_PX = 5376.0
_MAX_LIST_START = 32767
_MAX_SPACING = 400000  # Hundredths of a point, the most that the file format allows
_DEFAULT_FONT_SIZE = 12.0
_ALIGN = {"left": PP_ALIGN.LEFT, "center": PP_ALIGN.CENTER, "right": PP_ALIGN.RIGHT, "justify": PP_ALIGN.JUSTIFY}
ANCHOR = {"top": "t", "middle": "ctr", "bottom": "b"}

_LIST_INDENT = 40  # Indent (px) of each level of a list
# With their font, and half of their width relative to the font size. PowerPoint does not show "▪" of Arial
_BULLETS = {"bullet": ("•", "Arial", 0.175), "circle": ("○", "Arial", 0.3), "square": ("§", "Wingdings", 0.23)}
_NUMBERS = {
    "number": "arabicPeriod", "lower-alpha": "alphaLcPeriod", "upper-alpha": "alphaUcPeriod",
    "lower-roman": "romanLcPeriod", "upper-roman": "romanUcPeriod",
}
_ROMAN = (
    (1000, "m"), (900, "cm"), (500, "d"), (400, "cd"), (100, "c"), (90, "xc"), (50, "l"), (40, "xl"), (10, "x"),
    (9, "ix"), (5, "v"), (4, "iv"), (1, "i"),
)
VERTICAL = {"vertical-rl": "eaVert", "vertical-lr": "mongolianVert"}


def _format_number(number: int, style: str) -> str:
    """The number of a list item as text."""
    text = str(number)
    if style.endswith("alpha") and number > 0:
        text = chr(97 + (number - 1) % 26) * ((number - 1) // 26 + 1)
    elif style.endswith("roman"):
        text = ""
        for value, letters in _ROMAN:
            text += letters * (number // value)
            number %= value
    return text.upper() if style.startswith("upper") else text


def _get_bullet_indent(data: TextParagraph) -> float:
    """How far (px) a bullet or number is from the text. Browsers put numbers right next to it."""
    run = data.runs[0]
    size = run.font_size or _DEFAULT_FONT_SIZE
    if data.bullet_style in _BULLETS:
        return size * (0.46 + _BULLETS[data.bullet_style][2]) + 6.75
    text = f"{_format_number(data.bullet_number, data.bullet_style)}. "
    return size * sum(char_width(char, run.font_family, run.bold) for char in text)


def is_web_link(link: str) -> bool:
    """Links to pages or actions of draw.io (data:…) have no counterpart in PowerPoint."""
    return link.lower().startswith(("http://", "https://", "mailto:"))


def has_images(label: Optional[Label]) -> bool:
    return label is not None and any(run.image for paragraph in label.paragraphs for run in paragraph.runs)


def write_label(text_frame, label: Label, config: ConversionConfig, own_insets: Insets = (0.0, 0.0, 0.0, 0.0)) -> None:
    """Replace the content of a text frame. own_insets is what its shape keeps free besides the insets of the label."""
    text_frame.word_wrap = label.word_wrap
    text_frame.auto_size = None
    body = text_frame._txBody.bodyPr
    for side, inset, own_inset in zip("tlbr", label.insets, own_insets):
        body.set(f"{side}Ins", str(int(px_to_emu(inset - own_inset))))
    body.set("anchor", ANCHOR[label.vertical_align])
    if label.vertical:
        body.set("vert", "vert270")
    elif label.direction in VERTICAL:
        body.set("vert", VERTICAL[label.direction])
    if label.shrink:
        # PowerPoint cannot clip text, so make it small enough. It only finds the size itself when the text is edited
        autofit = ET.SubElement(body, a("normAutofit"))
        if label.scale < 1:
            autofit.set("fontScale", str(int(label.scale * 100 + 0.5) * 1000))
    write_paragraphs(text_frame, label, config)


def write_paragraphs(text_frame, label: Label, config: ConversionConfig) -> None:
    """Replace the paragraphs of a text frame."""
    for paragraph in list(text_frame._txBody.p_lst):
        text_frame._txBody.remove(paragraph)
    previous, list_start = None, 1
    for data in label.paragraphs:
        paragraph = text_frame.add_paragraph()
        paragraph.space_before = Pt(min(data.space_before_pt, _MAX_SPACE_PT))
        paragraph.space_after = Pt(min(data.space_after_pt or 0, _MAX_SPACE_PT))
        paragraph.line_spacing = (
            Pt(min(data.line_height * PT_PER_PX, _MAX_SPACE_PT)) if data.line_height
            else min(data.line_spacing, _MAX_LINE_SPACING)
        )
        paragraph.alignment = _ALIGN[data.align]
        if label.direction == "rtl":
            paragraph._p.get_or_add_pPr().set("rtl", "1")
        if data.indent and not data.list_level:
            paragraph._p.get_or_add_pPr().set("marL", _write_indent(data.indent))
        if data.rule:
            _add_rule(paragraph, data, label)
        if data.list_level:
            # PowerPoint counts on while neighbouring items have the same start number
            follows = previous is not None and (
                (previous.bullet_style, previous.list_level, previous.bullet_number + 1)
                == (data.bullet_style, data.list_level, data.bullet_number)
            )
            if not follows:
                list_start = data.bullet_number
            _set_bullet(paragraph, data, list_start)
        previous = data
        margin = 0.0
        has_block = any(is_block(run.formula) for run in data.runs)
        if has_block and data.align in ("center", "right") and not data.bullet_style:
            # PowerPoint for Mac puts such formulas too far to the left if the paragraph is indented
            margin = int(paragraph._p.get_or_add_pPr().attrib.pop("marL", 0)) / px_to_emu(1)
        for run_data in data.runs:
            _add_run(paragraph, run_data, data.align, label, config, margin)
        if not any(run.text for run in data.runs):
            # The height of an empty line does not depend on its run
            ET.SubElement(paragraph._p, a("endParaRPr"), sz=str(_get_size(data.runs[0]).centipoints))
    if not label.paragraphs:
        text_frame.add_paragraph()  # PowerPoint needs one


def _write_indent(indent: float) -> str:
    return str(int(px_to_emu(min(max(indent, 0.0), _MAX_INDENT_PX))))


def _add_rule(paragraph, data: TextParagraph, label: Label) -> None:
    """Draw a horizontal line as a struck out tab that is as wide as the text area."""
    top, left, bottom, right = label.insets
    is_upright = label.vertical or label.direction in VERTICAL
    width = max(label.h - top - bottom if is_upright else label.w - left - right, 1.0)
    tabs = ET.SubElement(paragraph._p.get_or_add_pPr(), a("tabLst"))
    ET.SubElement(tabs, a("tab"), pos=str(int(px_to_emu(width))), algn="l")
    data.runs[0] = replace(data.runs[0], text="\t", strike=True, underline=False)


def _set_bullet(paragraph, data: TextParagraph, start: int) -> None:
    """Indent a line of a list and add its bullet or number. Call it after setting the spacing."""
    properties = paragraph._p.get_or_add_pPr()
    properties.set("marL", _write_indent(_LIST_INDENT * data.list_level + data.indent))
    if data.bullet_style:
        properties.set("indent", str(-int(px_to_emu(_get_bullet_indent(data)))))
    if data.bullet_style in _NUMBERS:
        ET.SubElement(properties, a("buFont"), typeface="+mj-lt")
        number = ET.SubElement(properties, a("buAutoNum"), type=_NUMBERS[data.bullet_style])
        if start != 1:
            number.set("startAt", str(min(max(start, 1), _MAX_LIST_START)))
    elif data.bullet_style:
        char, font, _ = _BULLETS[data.bullet_style]
        ET.SubElement(properties, a("buFont"), typeface=font)
        ET.SubElement(properties, a("buChar"), char=char)


def _get_size(run: TextRun) -> Pt:
    return Pt(min(max(scale_font_size_for_pptx(run.font_size or _DEFAULT_FONT_SIZE), 1.0), _MAX_FONT_SIZE_PT))


def _add_run(
    paragraph, data: TextRun, align: str, label: Label, config: ConversionConfig, margin: float = 0.0,
) -> None:
    run = paragraph.add_run()
    run.text = clean_text(data.text)
    font, family = run.font, data.font_family or DRAWIO_DEFAULT_FONT_FAMILY
    family = clean_text(family)
    font.name = replace_font(family, config=config) or family
    if data.language:
        font._element.set("lang", data.language)
        font._element.set("altLang", "en-US")
        east_asian = east_asian_font(font.name, data.language)
        if east_asian:
            font._element.find(a("latin")).addnext(ET.Element(a("ea"), typeface=east_asian))
    font.size = _get_size(data)
    font.bold, font.italic, font.underline = data.bold, data.italic, data.underline
    font.fill.solid()
    font.color.rgb = RGBColor.from_string(data.font_color or "000000")
    if label.opacity < 1:
        font.color._xFill.find(a("srgbClr")).append(
            ET.Element(a("alpha"), val=str(round(label.opacity * 100000)))
        )
    if data.letter_spacing:
        font._element.set("spc", str(max(-_MAX_SPACING, min(_MAX_SPACING, round(data.letter_spacing * 75)))))
    if data.strike:
        font._element.set("strike", "sngStrike")
    if data.baseline:
        font._element.set("baseline", str(data.baseline * 1000))
    # The order of these elements matters to PowerPoint
    if label.shadow:
        effects = ET.Element(a("effectLst"))
        add_shadow(effects, label.shadow)
        font._element.find(a("latin")).addprevious(effects)
    background = data.background or label.background
    if background:
        highlight = ET.Element(a("highlight"))
        add_color(highlight, background, label.opacity)
        font._element.find(a("latin")).addprevious(highlight)
    if data.link and is_web_link(data.link) and not data.image:
        run.hyperlink.address = clean_text(data.link)
    if data.formula:
        # Space on one side moves what is in the center by half of it
        space = margin / (data.font_size or _DEFAULT_FONT_SIZE) if align == "center" else 0.0

        def relate(link: str) -> Optional[str]:
            if not is_web_link(link):
                return None
            return run.part.relate_to(clean_text(link), RELATIONSHIP_TYPE.HYPERLINK, is_external=True)

        write_formula(run._r, data.formula, align, relate, space)
