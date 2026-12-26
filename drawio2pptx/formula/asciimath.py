"""
Reads formulas in AsciiMath.
"""
import re
from typing import Callable, Dict, List, Optional, Tuple

from .mathml import (
    APPLY, SYMBOLS, FormulaError, Math, character, element, fence, row, scripts, set_alphabet, symbol, table, upright,
    words, write_math,
)

_DATA = SYMBOLS["asciimath"]
_NUMBER = re.compile(r"\d+(?:\.\d+)?|\.\d+")
_PAIRS = {"(": ")", "[": "]", "{": "}"}

# What the names stand for. Names of later kinds win over the same name before.
_KINDS: Dict[str, str] = {
    name: kind for kind in (
        "letters", "symbols", "operators", "large", "integrals", "words", "functions", "limits", "left", "right",
        "around", "accents", "under", "alphabets", "spaces", "others",
    ) for name in _DATA[kind]
}
_LONGEST = max(map(len, _KINDS))
_ONE_ARGUMENT = ("around", "accents", "under", "alphabets")

Token = Tuple[str, str]  # Kind and text


class _AsciiMathParser:
    def __init__(self, source: str, parse_color: Callable[[str], Optional[str]]):
        self.source = source
        self.position = 0
        self.parse_color = parse_color

    # ---- tokens ----
    def peek(self) -> Token:
        while self.source[self.position:self.position + 1].isspace():
            self.position += 1
        rest = self.source[self.position:self.position + _LONGEST]
        if not rest:
            return "end", ""
        for length in range(len(rest), 0, -1):
            if rest[:length] in _KINDS:
                return _KINDS[rest[:length]], rest[:length]
        number = _NUMBER.match(self.source, self.position)
        return ("number", number.group()) if number else ("character", rest[0])

    def next(self) -> Token:
        token = self.peek()
        self.position += len(token[1])
        return token

    def read_text(self) -> str:
        """Read the text of an argument in brackets."""
        self.peek()
        closing = _PAIRS.get(self.source[self.position:self.position + 1])
        end = self.source.find(closing, self.position) if closing else -1
        if end < 0:
            raise FormulaError("A text is missing")
        text, self.position = self.source[self.position + 1:end], end + 1
        return text

    # ---- the formula ----
    def read(self) -> Math:
        nodes = self.read_row()
        while self.peek()[0] != "end":  # A bracket that was not opened
            nodes.append(symbol("mo", _DATA["right"][self.next()[1]]))
            nodes.extend(self.read_row())
        return row(nodes)

    def read_row(self, is_absolute: bool = False) -> List[Math]:
        """Read up to the end or a closing bracket, or up to the second | of |x|."""
        nodes: List[Math] = []
        while self.peek()[0] not in ("end", "right") and not (is_absolute and self.peek()[1] == "|"):
            node = self.read_with_scripts()
            if self.peek()[1] == "/":
                self.next()
                divisor = element("mrow") if self.peek()[0] in ("end", "right") else self.read_with_scripts()
                node = element("mfrac", _unwrap(node), _unwrap(divisor))
            nodes.append(node)
        return nodes

    def read_with_scripts(self) -> Math:
        kind, name = self.peek()
        node = self.read_simple()
        if kind in ("functions", "limits"):
            return self.apply(self.add_scripts(node, kind == "limits"))
        return self.add_scripts(node, kind == "large" or name in ("ubrace", "underbrace", "obrace", "overbrace"))

    def add_scripts(self, node: Math, has_limits: bool) -> Math:
        lower = upper = None
        if self.peek()[1] == "_":
            lower = self.read_script()
        if self.peek()[1] == "^":
            upper = self.read_script()
        return scripts(node, lower, upper, has_limits)

    def read_script(self) -> Math:
        self.next()
        if self.peek()[1] == "-":
            self.next()
            return element("mrow", symbol("mo", "−"), _unwrap(self.read_simple()))
        return _unwrap(self.read_simple())

    def apply(self, function: Math) -> Math:
        """Add what a function is applied to."""
        kind, name = self.peek()
        if kind in ("end", "right", "operators") or name in ("/", "|", ",", "+", "="):
            return function
        content = self.read_with_scripts()
        is_fence = content.tag == "mrow" and len(content) and content[0].get("fence")
        return element("mrow", function, *([] if is_fence else [symbol("mo", APPLY)]), content)

    def read_simple(self) -> Math:
        """Read a symbol, something in brackets, or a command with its arguments."""
        kind, name = self.next()
        if kind == "end":
            return element("mrow")
        if kind == "right":
            self.position -= len(name)
            return element("mrow")
        if kind == "number":
            return symbol("mn", name)
        if kind == "letters":
            return symbol("mi", _DATA[kind][name])
        if kind == "symbols":
            return upright(_DATA[kind][name])
        if kind in ("operators", "large", "integrals"):
            return symbol("mo", _DATA[kind][name])
        if kind == "words":
            return words(f" {name} ")
        if kind == "functions":
            return symbol("mi", name)
        if kind == "limits":
            return symbol("mi", _DATA[kind][name])
        if kind == "spaces":
            return element("mspace", width=_DATA[kind][name])
        if kind == "left":
            return self.read_brackets(_DATA[kind][name])
        if kind in _ONE_ARGUMENT or kind == "others":
            return self.read_command(kind, name)
        if name == "|":
            return self.read_absolute()
        if name == '"':
            end = self.source.find('"', self.position)
            end = len(self.source) if end < 0 else end
            text, self.position = self.source[self.position:end], end + 1
            return words(text)
        if name in ("f", "g") and self.peek()[1] == "(":
            return element("mrow", symbol("mi", name), self.read_simple())
        return character(name)

    def read_command(self, kind: str, name: str) -> Math:
        if name in ("text", "mbox"):
            return words(self.read_text())
        if name == "color":
            color = self.parse_color(self.read_text())
            content = _unwrap(self.read_simple())
            return element("mstyle", content, mathcolor=f"#{color}") if color else content
        content = _unwrap(self.read_simple())
        if kind == "around":
            brackets = _DATA[kind][name]
            return fence(brackets[0], [content], brackets[1])
        if kind == "accents":
            return element("mover", content, symbol("mo", _DATA[kind][name]), accent="true")
        if kind == "under":
            return element("munder", content, symbol("mo", _DATA[kind][name]), accentunder="true")
        if kind == "alphabets":
            return set_alphabet(content, _DATA[kind][name])
        if name == "sqrt":
            return element("msqrt", content)
        if name == "cancel":
            return element("menclose", content, notation="updiagonalstrike")
        second = _unwrap(self.read_simple())
        if name == "frac":
            return element("mfrac", content, second)
        if name == "root":
            return element("mroot", second, content)
        return element("munder" if name == "underset" else "mover", second, content)

    # ---- brackets ----
    def read_brackets(self, opening: str) -> Math:
        content = self.read_row()
        kind, name = self.next()
        if kind == "end":  # The bracket is not closed
            return element("mrow", symbol("mo", opening), *content)
        matrix = _read_matrix(content)
        if matrix is not None and name == ":}":  # Cases
            matrix.set("columnalign", "left")
        return fence(opening, [matrix if matrix is not None else row(content)], _DATA["right"][name])

    def read_absolute(self) -> Math:
        """Read |x|. A single | is a symbol."""
        start = self.position
        content = self.read_row(is_absolute=True)
        if content and self.peek()[1] == "|":
            self.next()
            return fence("|", [row(content)], "|")
        self.position = start
        return symbol("mo", "∣")


def _unwrap(node: Math) -> Math:
    """Remove the brackets that only show what belongs together."""
    if node.tag == "mrow" and len(node) == 3 and node[0].get("fence") and node[0].text in _PAIRS:
        return node[1]
    return node


def _read_matrix(content: List[Math]) -> Optional[Math]:
    """Return a table for [a, b], [c, d], or None if it is something else."""
    if len(content) < 3 or any(node.tag != "mo" or node.text != "," for node in content[1::2]):
        return None
    if any(node.tag != "mrow" or len(node) != 3 or not node[0].get("fence") for node in content[::2]):
        return None
    brackets = {(node[0].text, node[2].text) for node in content[::2]}
    if len(content) % 2 == 0 or brackets not in ({("(", ")")}, {("[", "]")}):
        return None
    rows = []
    for line in content[::2]:
        cells: List[List[Math]] = [[]]
        for node in list(line[1]) if line[1].tag == "mrow" and not line[1].get("fence") else [line[1]]:
            if node.tag == "mo" and node.text == ",":
                cells.append([])
            else:
                cells[-1].append(node)
        rows.append([row(cell) for cell in cells])
    if len({len(cells) for cells in rows}) > 1:
        return None
    return table(rows)


def asciimath_to_mathml(source: str, parse_color: Callable[[str], Optional[str]]) -> str:
    """Convert a formula. See latex_to_mathml."""
    return write_math(_AsciiMathParser(source, parse_color).read(), False)
