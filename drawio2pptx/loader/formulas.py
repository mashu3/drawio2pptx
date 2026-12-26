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
from ..formula.mathml import FormulaError
from ..logger import ConversionLogger
from ..model.intermediate import TextParagraph, TextRun

ColorParser = Callable[[str], Optional[str]]

_BREAK = re.compile(r"<br\b[^>]*>", re.IGNORECASE)
_LINE_END = re.compile(r"[ \t]*(<br\b[^>]*>|\n)", re.IGNORECASE)
_START = re.compile(r"\\\$|\$\$|\\\(|\\\[|\\begin\{([A-Za-z]+\*?)\}|`")
_CLOSING = {"$$": "$$", "\\(": "\\)", "\\[": "\\]", "`": "`"}
_TAG = re.compile(r"<(?!br\b)[/!]?[A-Za-z]", re.IGNORECASE)
_BRACES = re.compile(r"\\.|[{}]", re.DOTALL)

# Characters of a marked formula are moved to an area of Unicode that is not used by anything else
_OFFSET = 0xF0000
_MARKED = re.compile("([\U000f0000-\U000fffff]+)")


def _is_balanced(source: str) -> bool:
    depth = 0
    for match in _BRACES.finditer(source):
        depth += {"{": 1, "}": -1}.get(match.group(), 0)
        if depth < 0:
            return False
    return depth == 0


def _find(label: str, start: "re.Match[str]", is_html: bool = False) -> Optional[int]:
    """Return where the formula ends, or None if there is none. In HTML, tags end the search."""
    opening = start.group()
    closing = _CLOSING.get(opening) or f"\\end{{{start.group(1)}}}"
    tag = _TAG.search(label, start.end()) if is_html else None
    limit = tag.start() if tag else len(label)
    end = label.find(closing, start.end(), limit)
    while end > start.end():
        if opening == "`" or _is_balanced(label[start.end():end]):
            return end + len(closing)
        end = label.find(closing, end + 1, limit)
    return None


def _convert(source: str, parse_color: ColorParser) -> str:
    """Convert a formula with what is around it, such as $$, to MathML."""
    if source.startswith("`"):
        return asciimath_to_mathml(source[1:-1], parse_color)
    is_block = not source.startswith("\\(")
    return latex_to_mathml(source if source.startswith("\\begin") else source[2:-2], is_block, parse_color)


def _mark(source: str) -> str:
    units = source.encode("utf-16-be", "surrogatepass")
    return "".join(chr(_OFFSET + high * 256 + low) for high, low in zip(units[::2], units[1::2]))


def _unmark(text: str) -> str:
    units = b"".join((ord(char) - _OFFSET).to_bytes(2, "big") for char in text)
    return units.decode("utf-16-be", "surrogatepass")


def mark_formulas(label: str, is_html: bool, parse_color: ColorParser, logger: Optional[ConversionLogger]) -> str:
    """Mark the formulas in a label. Those that cannot be converted stay text."""
    result, position = "", 0
    while True:
        start = _START.search(label, position)
        if not start:
            return result + label[position:]
        result += label[position:start.start()]
        position = start.end()
        if start.group() == "\\$":
            result += "$"
            continue
        end = _find(label, start, is_html)
        source = label[start.start():end]
        if is_html:
            source = html_module.unescape(_BREAK.sub("\n", source)).replace("\u00a0", " ")
        try:
            if end is None:
                raise FormulaError("No end")
            _convert(source, parse_color)
        except (FormulaError, RecursionError):
            if end is not None and logger:
                logger.warning(f"The formula {source} is shown as its source")
            position = end or position
            result += label[start.start():position]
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
            if part:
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


def is_block(run: TextRun) -> bool:
    """Whether a run is a formula that has a line of its own."""
    return run.formula is not None and run.formula.startswith('<math display="block"')


def _split_paragraph(paragraph: TextParagraph) -> List[TextParagraph]:
    """Give formulas a line of their own where they need it."""
    lines: List[List[TextRun]] = [[]]
    for run in paragraph.runs:
        if is_block(run):
            lines += [[run], []]
        else:
            lines[-1].append(run)
    if len(lines) == 1:
        return [paragraph]
    lines = [runs for runs in lines if "".join(run.text for run in runs).strip()]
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
        (line.runs[0].font_size or 12.0) * 0.75 if line.runs and is_block(line.runs[0]) else 0.0 for line in result
    ]
    for index, line in enumerate(result[:-1]):
        margin = max(margins[index:index + 2])
        if margin:
            line.space_after_pt = (line.space_after_pt or 0.0) + margin
    return result
