"""
Finds the formulas in labels.

draw.io looks for them in the finished label, where <br> does not end a formula, but other tags do. So they
are marked in the source of the labels, before those are taken apart, and turned into MathML after that.
"""
import html as html_module
import re
from dataclasses import replace
from typing import Callable, List, Optional

from ..formula.asciimath import asciimath_to_mathml
from ..formula.latex import latex_to_mathml
from ..formula.mathml import FormulaError, is_block
from ..logger import ConversionLogger
from ..model.intermediate import TextParagraph, TextRun

ColorParser = Callable[[str], Optional[str]]

_BREAK = re.compile(r"<br\b[^>]*>", re.IGNORECASE)
_LINE_END = re.compile(r"[ \t]*(<br\b[^>]*>|\n)", re.IGNORECASE)
_START = re.compile(r"\\\$|\$\$|\\\(|\\\[|\\begin\{([A-Za-z]+\*?)\}|`")
_CLOSING = {"$$": "$$", "\\(": "\\)", "\\[": "\\]", "`": "`"}
_TAG = re.compile(r"<(?!br\b)[/!]?[A-Za-z]", re.IGNORECASE)
_ELEMENT = re.compile(r"<(/?)[A-Za-z][^<>]*?(/?)>")
_BRACES = re.compile(r"\\.|[{}]", re.DOTALL)

_MAX_LENGTH = 10_000  # Of formulas
_MAX_DEPTH = 150  # Of elements of MathML in others
_MAX_UNFINISHED = 200  # Formulas without an end in a label

# Characters of a marked formula are moved to an area of Unicode that is not used by anything else
_OFFSET = 0xF0000
_MARKED = re.compile("([\U000f0000-\U000fffff]+)")


def _find(label: str, start: "re.Match[str]", is_html: bool = False) -> Optional[int]:
    """Return where the formula ends, or None if there is none. In HTML, tags end the search."""
    opening = start.group()
    closing = _CLOSING.get(opening) or f"\\end{{{start.group(1)}}}"
    limit = min(len(label), start.end() + _MAX_LENGTH)
    tag = _TAG.search(label, start.end(), limit) if is_html else None
    limit = tag.start() if tag else limit
    braces, depth = _BRACES.finditer(label, start.end(), limit), 0
    brace = next(braces, None)
    end = label.find(closing, start.end(), limit)
    while end > start.end():
        while opening != "`" and brace and brace.start() < end:
            depth += {"{": 1, "}": -1}.get(brace.group(), 0)
            if depth < 0:
                return None
            brace = next(braces, None)
        if depth == 0:
            return end + len(closing)
        end = label.find(closing, end + 1, limit)
    return None


def _check_depth(mathml: str) -> str:
    """Return MathML unchanged. Raises a FormulaError if it has too many elements in others."""
    depth = 0
    for closing, empty in _ELEMENT.findall(mathml):
        depth += -1 if closing else 0 if empty else 1
        if depth > _MAX_DEPTH:
            raise FormulaError("Too many parts in others")
    return mathml


def _convert(source: str, parse_color: ColorParser) -> str:
    """Convert a formula with what is around it, such as $$, to MathML."""
    if source.startswith("`"):
        return _check_depth(asciimath_to_mathml(source[1:-1], parse_color))
    content = source if source.startswith("\\begin") else source[2:-2]
    return _check_depth(latex_to_mathml(content, not source.startswith("\\("), parse_color))


def _mark(source: str) -> str:
    units = source.encode("utf-16-be", "surrogatepass")
    return "".join(chr(_OFFSET + high * 256 + low) for high, low in zip(units[::2], units[1::2]))


def _unmark(text: str) -> str:
    units = b"".join((ord(char) - _OFFSET).to_bytes(2, "big") for char in text)
    return units.decode("utf-16-be", "surrogatepass")


def mark_formulas(label: str, is_html: bool, parse_color: ColorParser, logger: Optional[ConversionLogger]) -> str:
    """Mark the formulas in a label. Those that cannot be converted stay text."""
    result, position, unfinished = "", 0, 0
    while True:
        start = _START.search(label, position)
        if not start or unfinished >= _MAX_UNFINISHED:
            return result + label[position:]
        result += label[position:start.start()]
        position = start.end()
        if start.group() == "\\$":
            result += "$"
            continue
        end = _find(label, start, is_html)
        if end is None:
            result += start.group()
            unfinished += 1
            continue
        source = label[start.start():end]
        if is_html:
            source = html_module.unescape(_BREAK.sub("\n", source)).replace("\u00a0", " ")
        try:
            _convert(source, parse_color)
        except (FormulaError, RecursionError):
            if logger:
                logger.warning(f"The formula {source} is shown as its source")
            position = end
            result += label[start.start():end]
            continue
        position = end
        result += _mark(source)
        # A line break after a formula with a line of its own makes an empty line
        line_end = None if source[:2] in ("\\(",) or source[0] == "`" else _LINE_END.match(label, position)
        if line_end:
            result += line_end.group(1)


def _split_run(run: TextRun, parse_color: ColorParser) -> List[TextRun]:
    """Return the parts of a run, in which marked formulas have become real ones."""
    runs = []
    for index, part in enumerate(_MARKED.split(run.text)):
        if index % 2 == 0:
            if part or not run.text:  # Empty lines and rules have no text
                runs.append(replace(run, text=part))
            continue
        text, position = _unmark(part), 0
        formulas: List[TextRun] = []
        while position < len(text):
            start = _START.match(text, position)
            end = _find(text, start) if start else None
            if end is None:
                formulas = [replace(run, text=part)]  # A character of a font with icons
                break
            source = text[position:end]
            formulas.append(replace(run, text=source, formula=_convert(source, parse_color)))
            position = end
        runs += formulas
    return runs


def _split_paragraph(paragraph: TextParagraph) -> List[TextParagraph]:
    """Give formulas a line of their own where they need it."""
    lines: List[List[TextRun]] = [[]]
    for run in paragraph.runs:
        if is_block(run.formula):
            lines += [[run], []]
        else:
            lines[-1].append(run)
    if len(lines) == 1:
        return [paragraph]
    lines = [runs for runs in lines if any(run.image or run.text.strip() for run in runs)]
    last = len(lines) - 1
    return [replace(
        paragraph, runs=runs, bullet_style=None if index else paragraph.bullet_style,
        space_before_pt=0.0 if index else paragraph.space_before_pt,
        space_after_pt=paragraph.space_after_pt if index == last else None,
    ) for index, runs in enumerate(lines)]


def read_formulas(paragraphs: List[TextParagraph], parse_color: ColorParser) -> List[TextParagraph]:
    """Turn marked formulas into real ones."""
    if not any(_MARKED.search(run.text) for paragraph in paragraphs for run in paragraph.runs):
        return paragraphs
    result = []
    for paragraph in paragraphs:
        runs = [part for run in paragraph.runs for part in _split_run(run, parse_color)]
        result += _split_paragraph(replace(paragraph, runs=runs))
    # Formulas with a line of their own have some space around them. PowerPoint ignores the one before them.
    margins = [
        (line.runs[0].font_size or 12.0) * 0.75 if line.runs and is_block(line.runs[0].formula) else 0.0
        for line in result
    ]
    for index, line in enumerate(result[:-1]):
        margin = max(margins[index:index + 2])
        if margin:
            line.space_after_pt = (line.space_after_pt or 0.0) + margin
    return result
