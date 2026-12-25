"""
Writes labels into the text frames of PowerPoint.
"""
from typing import Optional

from lxml import etree as ET
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.util import Pt

from ..config import ConversionConfig
from ..fonts import DRAWIO_DEFAULT_FONT_FAMILY, replace_font
from ..geom.units import px_to_emu, scale_font_size_for_pptx
from ..model.intermediate import Label, TextParagraph, TextRun
from .xml import a, add_color

_DEFAULT_FONT_SIZE = 12.0
_ALIGN = {"left": PP_ALIGN.LEFT, "center": PP_ALIGN.CENTER, "right": PP_ALIGN.RIGHT}
_ANCHOR = {"top": "t", "middle": "ctr", "bottom": "b"}

# Indent (px) of each level of a list is twice this, which is close to the 40px of browsers
_LIST_INDENT = 18


def is_web_link(link: str) -> bool:
    """Links to pages or actions of draw.io (data:…) have no counterpart in PowerPoint."""
    return link.lower().startswith(("http://", "https://", "mailto:"))


def write_label(text_frame, label: Label, config: ConversionConfig) -> None:
    """Replace the content of a text frame."""
    text_frame.word_wrap = label.word_wrap
    text_frame.auto_size = None
    body = text_frame._txBody.bodyPr
    for side, inset in zip("tlbr", label.insets):
        body.set(f"{side}Ins", str(int(px_to_emu(inset))))
    body.set("anchor", _ANCHOR[label.vertical_align])
    if label.vertical:
        body.set("vert", "vert270")
    if label.shrink:
        # PowerPoint cannot clip text, so make it small enough
        ET.SubElement(body, a("normAutofit"))
    for paragraph in list(text_frame._txBody.p_lst):
        text_frame._txBody.remove(paragraph)
    _add_paragraphs(text_frame, label, config)


def _add_paragraphs(text_frame, label: Label, config: ConversionConfig) -> None:
    previous, list_start = None, 1
    for data in label.paragraphs:
        paragraph = text_frame.add_paragraph()
        paragraph.space_before = Pt(0)
        paragraph.space_after = Pt(data.space_after_pt or 0)
        paragraph.line_spacing = 1.0
        paragraph.alignment = _ALIGN[data.align]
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
        for run_data in data.runs:
            _add_run(paragraph, run_data, label.background, config)


def _set_bullet(paragraph, data: TextParagraph, start: int) -> None:
    """Indent a line of a list and add its bullet or number. Call it after setting the spacing."""
    properties = paragraph._p.get_or_add_pPr()
    indent = int(px_to_emu(_LIST_INDENT))
    properties.set("marL", str(2 * indent * data.list_level))
    if data.bullet_style:
        properties.set("indent", str(-indent))
    if data.bullet_style == "number":
        ET.SubElement(properties, a("buFont"), typeface="+mj-lt")
        number = ET.SubElement(properties, a("buAutoNum"), type="arabicPeriod")
        if start != 1:
            number.set("startAt", str(start))
    elif data.bullet_style:
        ET.SubElement(properties, a("buFont"), typeface="Arial")
        ET.SubElement(properties, a("buChar"), char="•")


def _add_run(paragraph, data: TextRun, background: Optional[str], config: ConversionConfig) -> None:
    run = paragraph.add_run()
    run.text = data.text
    font, family = run.font, data.font_family or DRAWIO_DEFAULT_FONT_FAMILY
    font.name = replace_font(family, config=config) or family
    font.size = Pt(scale_font_size_for_pptx(data.font_size or _DEFAULT_FONT_SIZE))
    font.bold, font.italic, font.underline = data.bold, data.italic, data.underline
    font.color.rgb = RGBColor.from_string(data.font_color or "000000")
    if data.strike:
        font._element.set("strike", "sngStrike")
    if data.baseline:
        font._element.set("baseline", str(data.baseline * 1000))
    if background:
        # The order of these elements matters to PowerPoint
        highlight = ET.Element(a("highlight"))
        add_color(highlight, background)
        font._element.find(a("latin")).addprevious(highlight)
    if data.link and is_web_link(data.link):
        run.hyperlink.address = data.link
