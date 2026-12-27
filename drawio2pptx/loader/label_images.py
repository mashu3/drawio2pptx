"""
Images in labels.

The text of PowerPoint cannot have images in it. The text gets an empty space of the same size, and the image
goes on top of it. Its position is estimated from the size of the text around it.
"""
import re
from dataclasses import dataclass, field, replace
from typing import Dict, List, Optional, Tuple

from ..fonts import char_width
from ..formula.size import measure
from ..media.image_utils import get_data_uri_size
from ..model.intermediate import InlineImage, Label, TextParagraph, TextRun

# The character that is as wide and high as an image, in a font that every computer has a counterpart for
SPACE = "\u00a0"
_SPACE_FONT = "Arial"
_SPACE_WIDTH = 0.278

# Height of a line relative to the font size, and how much of it is above the baseline
_LINE_HEIGHT = 1.2
_ASCENT = 1.0
# Half of the height of small letters. Images in the middle of a line are centered on it
_MIDDLE = 0.26

_DEFAULT_FONT_SIZE = 12.0
# Size of images that do not tell their size (px)
_UNKNOWN_SIZE = 100.0
# Browsers show a small icon for images that are broken. Whether those of these types are is not known
_BROKEN_SIZE = 16.0
_BROKEN = re.compile(r"data:(?![^,]*(?:svg|webp|avif))", re.IGNORECASE)
# Indent (px) of each level of a list
_LIST_INDENT = 40.0


def read_image(
    source: str, width: Optional[float], height: Optional[float], vertical_align: str, font_size: float,
) -> InlineImage:
    """Create an image of the given size. What is None comes from the image itself."""
    is_known = width is not None and height is not None
    if not is_known:
        size = get_data_uri_size(source)
        is_known = size is not None
        if size is None and _BROKEN.match(source):
            width, height = width or _BROKEN_SIZE, height or _BROKEN_SIZE
        natural_width, natural_height = size or (_UNKNOWN_SIZE, _UNKNOWN_SIZE)
        if width is None:
            width = natural_width if height is None else height * natural_width / natural_height
        if height is None:
            height = width * natural_height / natural_width
    rise = height / 2 + _MIDDLE * font_size if vertical_align == "middle" else height
    return InlineImage(source, w=width, h=height, stretch=is_known, rise=rise)


def _get_depth(paragraph: TextParagraph) -> float:
    """How far a line that only has images reaches below the baseline."""
    return max(
        run.image.h - run.image.rise if run.image else (_LINE_HEIGHT - _ASCENT) * (run.font_size or _DEFAULT_FONT_SIZE)
        for run in [*paragraph.runs, TextRun("", font_size=paragraph.runs[0].font_size)]
    )


def reserve_space(paragraphs: List[TextParagraph]) -> None:
    """Make the spaces that stand for images as large as these."""
    for paragraph in paragraphs:
        images = [run.image for run in paragraph.runs if run.image]
        if not images:
            continue
        only_images = all(run.image or not run.formula and not run.text.strip() for run in paragraph.runs)
        if only_images:
            # The baseline has the space of the font around it, as in browsers
            size = max(run.font_size or _DEFAULT_FONT_SIZE for run in paragraph.runs)
            paragraph.line_height = max(*(image.rise for image in images), _ASCENT * size) + _get_depth(paragraph)
        for index, run in enumerate(paragraph.runs):
            if run.image:
                size = run.font_size or _DEFAULT_FONT_SIZE
                if not only_images:
                    size = max(size, run.image.h / _LINE_HEIGHT, run.image.rise / _ASCENT)
                paragraph.runs[index] = TextRun(
                    SPACE, _SPACE_FONT, size, link=run.link, letter_spacing=run.image.w - _SPACE_WIDTH * size,
                    image=run.image,
                )


# Hebrew and Arabic. Other text runs from left to right even if the direction of the label is "rtl"
_RTL_LETTER = re.compile("[\u0590-\u08ff]")


@dataclass
class _Line:
    """A line after wrapping, or a word."""
    width: float = 0.0
    height: float = 0.0
    images: List[Tuple[float, InlineImage]] = field(default_factory=list)  # With their position in the line

    def add(self, other: "_Line") -> None:
        self.images += [(self.width + x, image) for x, image in other.images]
        self.width += other.width
        self.height = max(self.height, other.height)


def _split_words(paragraph: TextParagraph) -> List[Tuple[bool, List[_Line]]]:
    """Whether each word is a space, and its characters as lines of their own."""
    words: List[Tuple[bool, List[_Line]]] = [(False, [])]
    for run in paragraph.runs:
        size = run.font_size or _DEFAULT_FONT_SIZE
        height = paragraph.line_height or size * _LINE_HEIGHT * paragraph.line_spacing
        if run.image:
            # PowerPoint keeps the space for an image on the same line as the word before it
            parts = [_Line(run.image.w, height, [(0.0, run.image)])]
            while words and (words[-1][0] or not words[-1][1]):
                parts = words.pop()[1] + parts
            if words:
                words[-1][1].extend(parts)
            else:
                words.append((False, parts))
        elif run.formula:
            width, formula_height = measure(run.formula)
            words[-1][1].append(_Line(width * size, max(formula_height * size, height)))
        else:
            for char in run.text:
                part = _Line(char_width(char, run.font_family, run.bold) * size + run.letter_spacing, height)
                if char == " " or char > "\u2e7f":
                    words += [(char == " ", [part]), (False, [])]
                else:
                    words[-1][1].append(part)
    return [word for word in words if word[1]]


def _wrap(paragraph: TextParagraph, space: float) -> List[_Line]:
    """The lines of a paragraph in an area of the given width."""
    lines, gap = [_Line()], _Line()
    for is_space, parts in _split_words(paragraph):
        if is_space:
            gap.add(parts[0])
            continue
        whole = _Line()
        for part in parts:
            whole.add(part)
        # PowerPoint breaks words that are longer than a line
        for part in parts if whole.width > space else [whole]:
            if lines[-1].width and lines[-1].width + gap.width + part.width > space + 0.01:
                lines.append(_Line())
            else:
                lines[-1].add(gap)
            gap = _Line()
            lines[-1].add(part)
    if not lines[-1].height:
        size = max((run.font_size or _DEFAULT_FONT_SIZE for run in paragraph.runs), default=_DEFAULT_FONT_SIZE)
        lines[-1].height = size * _LINE_HEIGHT * paragraph.line_spacing
    return lines


def longest_word(paragraphs: List[TextParagraph]) -> float:
    """The width that a text needs at least (px)."""
    return max((
        paragraph.indent + _LIST_INDENT * paragraph.list_level + sum(part.width for part in parts)
        for paragraph in paragraphs for is_space, parts in _split_words(paragraph) if not is_space
    ), default=0.0)


def measure_text(paragraphs: List[TextParagraph], width: float = float("inf")) -> Tuple[float, float]:
    """The size (px) of a text that wraps at the given width."""
    longest, height = 0.0, 0.0
    for index, paragraph in enumerate(paragraphs):
        indent = paragraph.indent + _LIST_INDENT * paragraph.list_level
        lines = _wrap(paragraph, max(width - indent, 1.0))
        longest = max(longest, indent + max(line.width for line in lines))
        height += sum(line.height for line in lines)
        height += paragraph.space_before_pt / 0.75 if index else 0.0
        height += (paragraph.space_after_pt or 0.0) / 0.75 if index < len(paragraphs) - 1 else 0.0
    return longest, height


def place_images(label: Label) -> Label:
    """Put the images of a label on the spaces for them. Call it whenever the box of the label has changed."""
    if not any(run.image for paragraph in label.paragraphs for run in paragraph.runs):
        return label
    top, left, bottom, right = label.insets
    width, height = label.w - left - right, label.h - top - bottom
    if label.vertical:
        width, height = height, width
    # The position and size of each line, relative to the area for the text
    y, is_rtl = 0.0, label.direction == "rtl"
    positions: Dict[int, Tuple[float, float]] = {}
    for index, paragraph in enumerate(label.paragraphs):
        y += paragraph.space_before_pt / 0.75 if index else 0.0
        is_mirrored = is_rtl and any(_RTL_LETTER.search(run.text) for run in paragraph.runs)
        indent = paragraph.indent + _LIST_INDENT * paragraph.list_level
        space = max(width - indent, 1.0)
        depth = _get_depth(paragraph) if paragraph.line_height else None
        for line in _wrap(paragraph, space if label.word_wrap else float("inf")):
            x = (space - line.width) * {"center": 0.5, "right": 1.0}.get(paragraph.align, 0.0)
            baseline = line.height * _ASCENT / _LINE_HEIGHT if depth is None else line.height - depth
            for image_x, image in line.images:
                if is_mirrored:
                    image_x = line.width - image_x - image.w
                positions[id(image)] = ((0.0 if is_rtl else indent) + x + image_x, y + baseline - image.rise)
            y += line.height
        y += (paragraph.space_after_pt or 0.0) / 0.75 if index < len(label.paragraphs) - 1 else 0.0
    start = (height - y) * {"middle": 0.5, "bottom": 1.0}.get(label.vertical_align, 0.0)

    def place(run: TextRun) -> TextRun:
        if not run.image:
            return run
        x, y = positions[id(run.image)]
        y += start
        w, h = run.image.w, run.image.h
        if label.vertical:
            # The text runs upwards. Images are turned around their center when they are drawn
            x, y = y + (h - w) / 2, width - x - (w + h) / 2
        return replace(run, image=replace(run.image, x=left + x, y=top + y, opacity=label.opacity))

    label.paragraphs = [
        replace(paragraph, runs=[place(run) for run in paragraph.runs]) for paragraph in label.paragraphs
    ]
    return label
