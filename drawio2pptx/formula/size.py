"""
Estimates the size of formulas.
"""
from typing import List, Tuple

from lxml import etree as ET

from .mathml import APPLY, Math

# Height of a line
_LINE = 1.2
_SCRIPT = 0.7

# How much larger the font of formulas is, so that its small letters are as high as those of the text around it
FONT_SCALE = 1.12

Size = Tuple[float, float]


def measure_nodes(nodes: List[Math]) -> Size:
    """Estimate the size of parts next to each other, relative to the font size."""
    sizes = [_measure(node) for node in nodes]
    return sum(width for width, _ in sizes), max([_LINE, *(height for _, height in sizes)])


def _measure(node: Math) -> Size:
    text = node.text or ""
    if node.tag == "mspace":
        return float(node.get("width", "0em")[:-2]), 0.0
    if node.tag in ("mi", "mn", "mtext"):
        return sum(1.0 if "\u2e7f" < char < "\U0001d400" else 0.55 for char in text), _LINE
    if node.tag == "mo":
        return 0.0 if text in ("", APPLY) else 0.4 if node.get("fence") or text in "()[]{},.!′" else 1.0, _LINE
    if node.tag == "mtable":
        rows = [[measure_nodes(list(cell)) for cell in line] for line in node]
        count = max(map(len, rows), default=0)
        widths = [max(line[index][0] for line in rows if index < len(line)) for index in range(count)]
        gap = 0.0 if node.get("columnspacing") else 1.0
        lines = sum(line != "none" for line in (node.get("rowlines") or "").split())
        return sum(widths) + gap * max(count - 1, 0), (
            sum(max(height for _, height in line) for line in rows) + 0.5 * lines
        )
    if node.tag in ("mfrac", "msub", "msup", "msubsup", "munder", "mover", "munderover", "mroot"):
        (width, height), *others = map(_measure, node)
        if node.tag == "mfrac":
            return max(width, others[0][0]) + 0.2, height + others[0][1]
        if node.tag == "mroot":
            return width + 1.0, height + 0.2
        if node.get("accent") or node.get("accentunder"):
            return width, height + 0.2
        script_width = max(other[0] for other in others) * _SCRIPT
        script_height = sum(other[1] for other in others) * _SCRIPT
        if node.tag.startswith("ms"):
            return width + script_width, height + script_height / 2
        return max(width, script_width), height + script_height
    width, height = measure_nodes(list(node))
    if node.tag == "mpadded":
        return 0.0 if "width" in node.attrib else width, 0.0 if "height" in node.attrib else height
    if node.tag == "msqrt":
        return width + 0.8, height + 0.2
    return width, height


def measure(formula: str) -> Size:
    """Estimate the width and height of a formula in MathML, relative to the size of the text around it."""
    width, height = measure_nodes(list(ET.fromstring(formula)))
    return width * FONT_SCALE, height * FONT_SCALE
