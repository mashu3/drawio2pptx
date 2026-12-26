"""
Builds formulas in MathML, the form in which the model keeps them.
"""
import json
from pathlib import Path
from typing import Iterable, List, Optional

from lxml import etree as ET

SYMBOLS = json.loads(Path(__file__).with_name("symbols.json").read_text(encoding="utf-8"))

# Goes between a function and what it is applied to
APPLY = "\u2061"

Math = ET._Element


class FormulaError(ValueError):
    """The formula has an error, or something that is not supported."""


def element(tag: str, *children: Math, **attributes: str) -> Math:
    result = ET.Element(tag, **attributes)
    result.extend(children)
    return result


def symbol(tag: str, text: str, **attributes: str) -> Math:
    """Create an identifier (mi), a number (mn), an operator (mo) or a text (mtext)."""
    result = ET.Element(tag, **attributes)
    result.text = text or None
    return result


def upright(text: str) -> Math:
    return symbol("mi", text, mathvariant="normal")


def words(text: str) -> Math:
    """A text. Its spaces count, unlike others in MathML."""
    return symbol("mtext", text.replace(" ", "\u00a0"))


def row(nodes: Iterable[Math]) -> Math:
    nodes = list(nodes)
    return nodes[0] if len(nodes) == 1 else element("mrow", *nodes)


def character(char: str) -> Math:
    """What a character stands for that has no special meaning."""
    if char > "\u2e7f" and char < "\U0001d400":
        return symbol("mtext", char)
    if char.isalpha():
        return symbol("mi", char)
    return symbol("mn" if char.isdecimal() else "mo", {"-": "−", "*": "∗"}.get(char, char))


def fence(opening: str, parts: List[Math], closing: str, separators: Iterable[str] = ()) -> Math:
    """Put brackets around something that are as high as it is."""
    result = element("mrow", symbol("mo", opening, fence="true"), parts[0])
    for separator, part in zip(separators, parts[1:]):
        result.append(symbol("mo", separator, separator="true"))
        result.append(part)
    result.append(symbol("mo", closing, fence="true"))
    return result


def scripts(base: Math, lower: Optional[Math], upper: Optional[Math], has_limits: bool) -> Math:
    """Add something below and above, or next to it."""
    if lower is None and upper is None:
        return base
    names = ("munder", "mover", "munderover") if has_limits else ("msub", "msup", "msubsup")
    if upper is None:
        return element(names[0], base, lower)
    if lower is None:
        return element(names[1], base, upper)
    return element(names[2], base, lower, upper)


def table(rows: List[List[Math]], **attributes: str) -> Math:
    return element("mtable", *(
        element("mtr", *(element("mtd", cell) for cell in cells)) for cells in rows
    ), **attributes)


def set_alphabet(root: Math, name: str) -> Math:
    """Set the alphabet of all letters, such as "bold". Upright letters that follow each other become a word."""
    for node in root.iter("mi", "mn"):
        if name == "italic" or name == "normal" and node.tag == "mn":
            node.attrib.pop("mathvariant", None)
        else:
            node.set("mathvariant", name)
    for node in root.iter("mtext"):
        if name.startswith("bold"):
            node.set("mathvariant", "bold")
    if name == "normal":
        for parent in [root, *root.iter("mrow")]:
            previous = None
            for node in list(parent):
                if previous is not None and previous.tag == node.tag == "mi":
                    previous.text += node.text
                    parent.remove(node)
                else:
                    previous = node
    return root


def is_block(formula: Optional[str]) -> bool:
    """Whether this is a formula that has a line of its own."""
    return formula is not None and formula.startswith('<math display="block"')


def write_math(content: Math, is_block: bool) -> str:
    """Return a formula as text."""
    math = element("math", content, **({"display": "block"} if is_block else {}))
    return ET.tostring(math, encoding="unicode")
