"""
Reads formulas in LaTeX.
"""
import math
import re
import unicodedata
from dataclasses import dataclass
from typing import Callable, Dict, List, Optional, Tuple

from .chemistry import chemistry_to_latex, unit_to_latex
from .mathml import (
    APPLY, SYMBOLS, FormulaError, Math, character, element, fence, row, scripts, set_alphabet, symbol,
    table, upright, words, write_math,
)

ColorParser = Callable[[str], Optional[str]]

_DATA = SYMBOLS["latex"]
_SPACE = re.compile(r"(?:\s|%[^\n]*(?:\n|$))+")
_TOKEN = re.compile(r"\\(?:[A-Za-z]+|.)|\d+(?:\.\d+)?|\.\d+|.", re.DOTALL)
_OPTION = re.compile(r"\s*\[([^\]]*)\]")
_LINE_SPACE = re.compile(r"\s*\[[^\]]*\]")

# These end a part of a formula, so they are wrong anywhere else
_ENDS = {"", "}", "&", "\\\\", "\\cr", "\\end", "\\right", "\\middle"}
_ROW_ENDS = ("\\\\", "\\cr")

_ALIGNED = {"align", "aligned", "alignat", "alignedat", "split", "eqnarray", "flalign"}
_CENTERED = {"gather", "gathered", "multline", "equation", "displaymath", "math"}
_CASES = {"cases": ("{", ""), "dcases": ("{", ""), "rcases": ("", "}")}
_FRACTIONS = {"frac", "dfrac", "tfrac", "cfrac"}
_BINOMIALS = {"binom", "dbinom", "tbinom"}
_SIDES = {"l": "left", "c": "center", "r": "right"}
_REPEATED_COLUMNS = re.compile(r"\*\{([0-9]{1,2})\}\{([^{}]*)\}")
_COLUMN_SPACES = re.compile(r"[@!<>]\{[^{}]*\}")
_COLUMN_WIDTHS = re.compile(r"[pmb]\{[^{}]*\}")
_BRACKETS = {"choose": "()", "brace": "{}", "brack": "[]"}
_LINES = {"\\hline": "solid", "\\hdashline": "dashed"}

_LENGTH = re.compile(r"\s*([+-]?)\s*([0-9]*\.?[0-9]+)\s*(em|ex|pt|pc|px|mu|cm|mm|in)")
_MAX_LENGTH = 20_000  # Of a formula whose commands are replaced by what they stand for
_UNITS = {
    "em": 1.0, "ex": 0.43, "pt": 0.1, "pc": 1.2, "px": 0.0625, "mu": 0.0556, "cm": 2.845, "mm": 0.2845, "in": 7.227,
}

_NAME = re.compile(r"\s*\{?\s*\\([A-Za-z]+|.)\s*\}?")
_COUNT = re.compile(r"\s*\[([0-9])\]")
_PARAMETERS = re.compile(r"(?:\s*#[1-9])*")
_PARAMETER = re.compile(r"(\\[A-Za-z]+)?#([1-9])")
_NOTATIONS = {
    "box": "box", "roundedbox": "box", "updiagonalstrike": "updiagonalstrike",
    "downdiagonalstrike": "downdiagonalstrike", "horizontalstrike": "horizontalstrike",
    "verticalstrike": "verticalstrike", "left": "left", "right": "right", "top": "top", "bottom": "bottom",
}
_BOXES = {
    "boxed": "box", "fbox": "box", "cancel": "updiagonalstrike", "bcancel": "downdiagonalstrike",
    "xcancel": "updiagonalstrike downdiagonalstrike",
}


class _Macros:
    """Commands that stand for other LaTeX, with the number of their arguments. Formulas can define their own."""

    def __init__(self) -> None:
        self.bodies: Dict[str, Tuple[int, str]] = {name: tuple(macro) for name, macro in _DATA["macros"].items()}
        self.count = 0

    def expand(self, name: str, arguments: List[str]) -> str:
        self.count += 1
        if self.count > 1000:
            raise FormulaError("A command stands for itself")

        def insert(match: "re.Match[str]") -> str:
            index = int(match.group(2)) - 1
            if index >= len(arguments):
                raise FormulaError("Unknown argument")
            return (f"{match.group(1)} " if match.group(1) else "") + arguments[index]

        return _PARAMETER.sub(insert, self.bodies[name][1]) + " "


@dataclass
class _Atom:
    """A part of a formula, before its scripts are added."""
    node: Math
    has_limits: bool = False  # Scripts go below and above
    is_function: bool = False


class _LatexParser:
    def __init__(self, source: str, is_block: bool, parse_color: ColorParser, macros: Optional[_Macros] = None):
        self.source = source
        self.position = 0
        self.is_block = is_block
        self.parse_color = parse_color
        self.macros = macros or _Macros()

    def parse(self, source: str, is_block: bool = False) -> Math:
        """Read another formula that is a part of this one."""
        return _LatexParser(source, is_block, self.parse_color, self.macros).read()

    def read(self) -> Math:
        lines = [row(self.read_until("", *_ROW_ENDS))]
        while self.next() in _ROW_ENDS:
            lines.append(row(self.read_until("", *_ROW_ENDS)))
        if len(lines) > 1 and not len(lines[-1]) and not lines[-1].text:
            lines.pop()
        return lines[0] if len(lines) == 1 else table([[line] for line in lines])

    # ---- tokens and arguments ----
    def peek(self) -> str:
        """The next command or character, or an empty text at the end. Macros are replaced by what they stand for."""
        while True:
            self.take(_SPACE)
            match = _TOKEN.match(self.source, self.position)
            token = match.group() if match else ""
            if token[:1] != "\\" or token[1:] not in self.macros.bodies:
                return token
            self.position += len(token)
            arguments = [self.read_text() for _ in range(self.macros.bodies[token[1:]][0])]
            self.insert(self.macros.expand(token[1:], arguments))

    def take(self, pattern: "re.Pattern[str]") -> "Optional[re.Match[str]]":
        match = pattern.match(self.source, self.position)
        if match:
            self.position = match.end()
        return match

    def insert(self, source: str) -> None:
        """Put something before the rest of the formula."""
        self.source = source + self.source[self.position:]
        self.position = 0
        if len(self.source) > _MAX_LENGTH:
            raise FormulaError("Too long")

    def next(self) -> str:
        token = self.peek()
        self.position += len(token)
        return token

    def read_argument(self, is_block: bool = False) -> Math:
        """Read a group in braces, or a single character or command."""
        before, self.is_block = self.is_block, is_block
        token = self.next()
        if token == "{":
            result = row(self.read_until("}"))
            self.next()
        elif token in _ENDS:
            raise FormulaError("An argument is missing")
        else:
            if token[0].isdigit():
                self.position -= len(token) - 1
                token = token[0]
            atom = self.read_atom(token)
            result = atom.node if atom else element("mrow")
        self.is_block = before
        return result

    def read_text(self) -> str:
        """Read an argument without looking at what it means."""
        token = self.next()
        if token != "{":
            return token
        start, depth = self.position, 1
        while depth:
            match = _TOKEN.match(self.source, self.position)
            if not match:
                raise FormulaError("A brace is missing")
            self.position = match.end()
            depth += {"{": 1, "}": -1}.get(match.group(), 0)
        return self.source[start:self.position - 1]

    def read_option(self) -> Optional[Math]:
        """Read an argument in square brackets, if there is one."""
        if self.peek() != "[":
            return None
        self.next()
        result = row(self.read_until("]"))
        self.next()
        return result

    # ---- rows ----
    def read_until(self, *ends: str) -> List[Math]:
        """Read everything up to one of the given tokens, which stays the next one."""
        nodes: List[Math] = []
        follows_function = False
        while self.peek() not in ends:
            token = self.next()
            name = token[1:]
            if token in _ENDS:
                raise FormulaError(f"Misplaced {token or 'end'}")
            if token in ("\\over", "\\above", "\\atop", "\\choose", "\\brace", "\\brack"):
                if name == "above":
                    self.read_length()
                line = {} if name in ("over", "above") else {"linethickness": "0"}
                fraction = element("mfrac", row(nodes), row(self.read_until(*ends)), **line)
                return [fence(_BRACKETS[name][0], [fraction], _BRACKETS[name][1]) if name in _BRACKETS else fraction]
            if len(name) <= 4 and name in _DATA["alphabets"]:  # Applies to all that follows, such as \bf
                return [*nodes, set_alphabet(element("mrow", *self.read_until(*ends)), _DATA["alphabets"][name])]
            atom = self.read_with_scripts(token)
            if atom:
                if follows_function and atom.node.tag not in ("mo", "mspace"):
                    nodes.append(symbol("mo", APPLY))
                nodes.append(atom.node)
                follows_function = atom.is_function
        return nodes

    def read_with_scripts(self, token: str) -> Optional[_Atom]:
        if token in ("^", "_", "'"):
            self.position -= 1
            atom: Optional[_Atom] = _Atom(element("mrow"))
        else:
            atom = self.read_atom(token)
        if not atom:
            return None
        lower: Optional[Math] = None
        upper: List[Math] = []
        has_upper = False
        while self.peek() in ("^", "_", "'", "\\limits", "\\nolimits"):
            token = self.next()
            if token == "'":
                upper.append(symbol("mo", "′"))
            elif token == "^" and not has_upper:
                upper.append(self.read_argument())
                has_upper = True
            elif token == "_" and lower is None:
                lower = self.read_argument()
            elif token in ("^", "_"):
                raise FormulaError("Double script")
            else:
                atom.has_limits = token == "\\limits"
        atom.node = scripts(atom.node, lower, row(upper) if upper else None, atom.has_limits)
        return atom

    # ---- single parts ----
    def read_atom(self, token: str) -> Optional[_Atom]:
        """Return what a token stands for, with its arguments. Some only change the layout."""
        if token == "{":
            node = element("mrow", *self.read_until("}"))
            self.next()
            return _Atom(node)
        if token == "~":
            return _Atom(element("mspace", width="0.25em"))
        if token[0] != "\\":
            return _Atom(symbol("mn", token) if len(token) > 1 else character(token))
        name = token[1:]
        for kind, tag in (("letters", "mi"), ("operators", "mo")):
            if name in _DATA[kind]:
                return _Atom(symbol(tag, _DATA[kind][name]))
        if name in _DATA["symbols"]:
            return _Atom(upright(_DATA["symbols"][name]))
        if name in _DATA["large"]:
            return _Atom(symbol("mo", _DATA["large"][name]), has_limits=self.is_block)
        if name in _DATA["integrals"]:
            return _Atom(symbol("mo", _DATA["integrals"][name]))
        if name in _DATA["functions"]:
            return _Atom(symbol("mi", name), is_function=True)
        if name in _DATA["limits"]:
            return _Atom(symbol("mi", _DATA["limits"][name]), has_limits=self.is_block, is_function=True)
        if name in _DATA["spaces"]:
            return _Atom(element("mspace", width=_DATA["spaces"][name]))
        if name in _DATA["ignored"]:
            if name in ("displaystyle", "textstyle"):
                self.is_block = name == "displaystyle"
            return None
        return self.read_command(name)

    def read_command(self, name: str) -> Optional[_Atom]:
        """Read a command with arguments."""
        if name in _FRACTIONS:
            is_block = name in ("dfrac", "cfrac")
            return _Atom(element("mfrac", self.read_argument(is_block), self.read_argument(is_block)))
        if name in _BINOMIALS:
            fraction = element("mfrac", self.read_argument(), self.read_argument(), linethickness="0")
            return _Atom(fence("(", [fraction], ")"))
        if name == "sqrt":
            degree = self.read_option()
            content = self.read_argument(self.is_block)
            return _Atom(element("msqrt", content) if degree is None else element("mroot", content, degree))
        if name in _DATA["accents"] or name in _DATA["under"]:
            is_above = name in _DATA["accents"]
            mark = symbol("mo", _DATA["accents" if is_above else "under"][name])
            tag, attribute = ("mover", "accent") if is_above else ("munder", "accentunder")
            node = element(tag, self.read_argument(self.is_block), mark, **{attribute: "true"})
            return _Atom(node, has_limits=name.endswith(("brace", "bracket", "paren")))
        if name in _DATA["arrows"]:
            below, above = self.read_option(), self.read_argument()
            return _Atom(scripts(symbol("mo", _DATA["arrows"][name], stretchy="true"), below, above, True))
        if name in _DATA["alphabets"]:
            return _Atom(set_alphabet(self.read_argument(self.is_block), _DATA["alphabets"][name]))
        if name in _DATA["texts"]:
            return _Atom(self.read_words(_DATA["texts"][name]))
        if name == "operatorname":
            has_limits = self.peek() == "*"
            if has_limits:
                self.next()
            node = set_alphabet(element("mrow", self.read_argument()), "normal")
            return _Atom(row(node), has_limits=has_limits and self.is_block, is_function=True)
        if name in ("overset", "stackrel", "underset"):
            mark, base = self.read_argument(), self.read_argument(self.is_block)
            return _Atom(element("munder" if name == "underset" else "mover", base, mark))
        if name in _BOXES:
            return _Atom(element("menclose", self.read_argument(self.is_block), notation=_BOXES[name]))
        if name == "phantom":
            return _Atom(element("mphantom", self.read_argument(self.is_block)))
        if name == "left":
            return _Atom(self.read_fence())
        if name == "begin":
            return _Atom(self.read_environment())
        if name == "substack":
            return _Atom(self.parse(self.read_text()))
        if name in ("ce", "pu"):
            return _Atom(self.parse((chemistry_to_latex if name == "ce" else unit_to_latex)(self.read_text())))
        if name == "not":
            node = self.read_argument()
            if node.tag not in ("mo", "mi"):
                raise FormulaError("\\not needs a symbol")
            node.text = unicodedata.normalize("NFC", node.text + "\u0338")
            return _Atom(node)
        if name == "mathop":
            return _Atom(self.read_argument(), has_limits=self.is_block)
        if name == "bmod":
            space = {"width": "0.222em"}
            return _Atom(element("mrow", element("mspace", **space), symbol("mi", "mod"), element("mspace", **space)))
        if name in ("pmod", "mod", "pod"):
            nodes = [] if name == "pod" else [symbol("mi", "mod"), element("mspace", width="0.333em")]
            nodes.append(self.read_argument())
            if name != "mod":
                nodes = [symbol("mo", "("), *nodes, symbol("mo", ")")]
            return _Atom(element("mrow", element("mspace", width="1em"), *nodes))
        if name in ("color", "textcolor", "colorbox", "fcolorbox", "bbox"):
            return _Atom(self.read_colors(name))
        if name in ("vphantom", "hphantom", "smash", "rlap"):
            content = self.read_argument(self.is_block)
            size = {"width": "0"} if name in ("vphantom", "rlap") else {"height": "0", "depth": "0"}
            if name in ("vphantom", "hphantom"):
                content = element("mphantom", content)
            return _Atom(element("mpadded", content, **size))
        if name in ("hspace", "mspace", "kern", "mkern", "hskip", "mskip"):
            width = self.read_length()
            return _Atom(element("mspace", width=f"{width:g}em")) if width else None
        if name in ("raise", "lower"):
            height = self.read_length() * (1 if name == "raise" else -1)
            content = self.read_argument(self.is_block)
            return _Atom(element("mpadded", content, voffset=f"{height:g}em") if height else content)
        if name == "href":
            link = "".join(self.read_text().split())
            return _Atom(element("mstyle", self.read_argument(self.is_block), mathcolor="#0000FF", href=link))
        if name == "genfrac":
            brackets = [self.read_text().strip() for _ in range(2)]
            line = {"linethickness": "0"} if re.match(r"0*\.?0+(?![.0-9])", self.read_text().strip()) else {}
            self.read_text()
            fraction = element("mfrac", self.read_argument(), self.read_argument(), **line)
            if not any(brackets):
                return _Atom(fraction)
            opening, closing = (
                _LatexParser(text or ".", False, self.parse_color).read_delimiter() for text in brackets
            )
            return _Atom(fence(opening, [fraction], closing))
        if name == "buildrel":
            mark = row(self.read_until("\\over"))
            self.next()
            return _Atom(element("mover", self.read_argument(self.is_block), mark))
        if name == "root":
            degree = row(self.read_until("\\of"))
            self.next()
            return _Atom(element("mroot", self.read_argument(self.is_block), degree))
        if name == "sideset":
            left, right, operator = self.read_text(), self.read_text(), self.next()
            self.insert(f"{{}}{left}\\mathop{{{operator}\\nolimits {right}}}")
            return None
        if name == "mathchoice":
            choices = [self.read_text() for _ in range(4)]
            return _Atom(self.parse(choices[0 if self.is_block else 1], self.is_block))
        if name == "enclose":
            notations = [_NOTATIONS.get(part) for part in re.split(r"[\s,]+", self.read_text().strip())]
            if None in notations:
                raise FormulaError("Unknown notation")
            return _Atom(element("menclose", self.read_argument(self.is_block), notation=" ".join(notations)))
        if name == "unicode":
            self.read_option()
            code = re.fullmatch(r"\s*(?:[xX]([0-9A-Fa-f]{1,5})|([0-9]{1,6}))\s*", self.read_text())
            number = int(code.group(1) or code.group(2), 16 if code.group(1) else 10) if code else 0
            if number < 32 or 0xD800 <= number < 0xE000 or number in (0xFFFE, 0xFFFF):
                raise FormulaError("Unknown character")
            return _Atom(words(chr(number)))
        if name == "tag":
            has_brackets = self.peek() != "*"
            if not has_brackets:
                self.next()
            text = self.read_text()
            return _Atom(element("mrow", element("mspace", width="2em"), words(f"({text})" if has_brackets else text)))
        if name in ("newcommand", "renewcommand", "def", "DeclareMathOperator"):
            self.define(name)
            return None
        if name == "label":
            self.read_text()
            return None
        raise FormulaError(f"\\{name} is not supported")

    def define(self, kind: str) -> None:
        """Read the definition of a command."""
        star = "*" if self.source.startswith("*", self.position) else ""
        self.position += len(star)
        name = self.take(_NAME)
        if not name:
            raise FormulaError("A name is missing")
        if kind == "def":
            parameters = self.take(_PARAMETERS)
            count = parameters.group().count("#") if parameters else 0
        else:
            option = self.take(_COUNT)
            count = int(option.group(1)) if option else 0
        if self.peek() != "{":
            raise FormulaError("Unknown kind of definition")
        body = self.read_text()
        self.macros.bodies[name.group(1)] = (
            count, f"\\operatorname{star}{{{body}}}" if kind == "DeclareMathOperator" else body,
        )

    def read_length(self) -> float:
        """Read a length, which can be in braces. Returns it relative to the font size."""
        if self.source.startswith("*", self.position):
            self.position += 1
        if self.peek() == "{":
            match = _LENGTH.match(self.read_text())
        else:
            match = self.take(_LENGTH)
        if not match:
            raise FormulaError("A length is missing")
        length = min(math.floor(float(match.group(2)) * _UNITS[match.group(3)] * 1000 + 0.5) / 1000, 100.0)
        return -length if match.group(1) == "-" else length

    def read_colors(self, name: str) -> Math:
        """Read something with a color for itself, its background or its border."""
        if name == "bbox":
            option = _OPTION.match(self.source, self.position)
            self.position = option.end() if option else self.position
            colors = [self.parse_color(part.strip()) for part in option.group(1).split(",")] if option else []
            attributes = {"mathbackground": f"#{color}" for color in colors if color}
            content = self.read_argument(self.is_block)
            return element("mstyle", content, **attributes) if attributes else content
        colors = [self.parse_color(self.read_text()) for _ in range(2 if name == "fcolorbox" else 1)]
        if name in ("color", "textcolor"):
            content = self.read_argument(self.is_block)
            return element("mstyle", content, mathcolor=f"#{colors[0]}") if colors[0] else content
        content = self.read_words("")
        if colors[-1]:
            content = element("mstyle", content, mathbackground=f"#{colors[-1]}")
        if name == "colorbox":
            return content
        border = {"mathcolor": f"#{colors[0]}"} if colors[0] else {}
        return element("menclose", content, notation="box", **border)

    def read_words(self, alphabet: str) -> Math:
        """Read text, in which parts between $ are formulas again."""
        nodes = []
        for index, part in enumerate(self.read_text().split("$")):
            if index % 2:
                nodes.append(self.parse(part))
            elif part:
                part = re.sub(r"\\([%$#&_{} ])", r"\1", re.sub(r"\s+", " ", part))
                if "\\" in part:
                    raise FormulaError("Commands in texts are not supported")
                nodes.append(words(part.replace("{", "").replace("}", "")))
                if alphabet:
                    nodes[-1].set("mathvariant", alphabet)
        return row(nodes)

    def read_delimiter(self) -> str:
        """Read a bracket after \\left, \\middle or \\right."""
        token = self.next()
        if token in (".", "<", ">"):
            return {".": "", "<": "⟨", ">": "⟩"}[token]
        if len(token) == 1 and token in "()[]|/":
            return token
        if token[1:] in _DATA["operators"]:
            return _DATA["operators"][token[1:]]
        raise FormulaError("Unknown bracket")

    def read_fence(self) -> Math:
        opening = self.read_delimiter()
        parts, separators = [row(self.read_until("\\middle", "\\right"))], []
        while self.next() == "\\middle":
            separators.append(self.read_delimiter())
            parts.append(row(self.read_until("\\middle", "\\right")))
        return fence(opening, parts, self.read_delimiter(), separators)

    def read_columns(self) -> Tuple[Dict[str, str], List[str]]:
        """Read the format of the columns of an array. Returns attributes, and where lines are around it."""
        text = _REPEATED_COLUMNS.sub(lambda match: match.group(2) * int(match.group(1)), self.read_text())
        text = _COLUMN_WIDTHS.sub("l", _COLUMN_SPACES.sub("", text))
        sides: List[str] = []
        lines = set()
        for char in text:
            if char in _SIDES:
                sides.append(_SIDES[char])
            elif char == "|":
                lines.add(len(sides))
        attributes = {"columnalign": " ".join(sides)}
        inner = ["solid" if index in lines else "none" for index in range(1, len(sides))]
        if "solid" in inner:
            attributes["columnlines"] = " ".join(inner)
        return attributes, ["left"] * (0 in lines) + ["right"] * (bool(sides) and len(sides) in lines)

    def read_environment(self) -> Math:
        name = self.read_text().rstrip("*")
        matrix = _DATA["matrices"].get(name)
        attributes = {}
        edges: List[str] = []
        if name in ("array", "subarray"):
            attributes, edges = self.read_columns()
        elif name in ("alignat", "alignedat"):
            self.read_text()
        elif matrix is None and name not in _ALIGNED | _CENTERED | set(_CASES):
            raise FormulaError(f"{name} is not supported")
        is_block, self.is_block = self.is_block, name in _ALIGNED | _CENTERED
        rows: List[List[Math]] = [[]]
        end = ""
        lines: Dict[int, str] = {}
        while end != "\\end":
            while not rows[-1] and self.peek() in _LINES:
                lines[len(rows) - 1] = _LINES[self.next()]
            rows[-1].append(row(self.read_until("&", "\\end", *_ROW_ENDS)))
            end = self.next()
            if end in _ROW_ENDS:
                rows.append([])
                space = _LINE_SPACE.match(self.source, self.position)
                self.position = space.end() if space else self.position
        if self.read_text().rstrip("*") != name:
            raise FormulaError("Environments overlap")
        self.is_block = is_block
        if len(rows) > 1 and len(rows[-1]) == 1 and rows[-1][0].tag == "mrow" and not len(rows[-1][0]):
            rows.pop()

        if name in _ALIGNED:
            sides = ("right", "left") if name != "eqnarray" else ("right", "center", "left")
            count = max(map(len, rows))
            attributes = {
                "columnalign": " ".join(sides[index % len(sides)] for index in range(count)), "columnspacing": "0em",
            }
        elif name in _CENTERED and len(rows) == len(rows[0]) == 1:
            return rows[0][0]
        elif name in _CASES:
            attributes["columnalign"] = "left"
        inner = [lines.get(index, "none") for index in range(1, len(rows))]
        if set(inner) - {"none"}:
            attributes["rowlines"] = " ".join(inner)
        edges += ["top"] * (0 in lines) + ["bottom"] * (len(rows) in lines)
        content = table(rows, **attributes)
        if edges:
            content = element("menclose", content, notation=" ".join(edges))
        if name in _CASES:
            opening, closing = _CASES[name]
            return fence(opening, [content], closing)
        return fence(matrix[0], [content], matrix[1]) if matrix else content


def latex_to_mathml(source: str, is_block: bool, parse_color: ColorParser) -> str:
    """
    Convert a formula.

    Args:
        source: The formula without what is around it, such as $$
        is_block: The formula has a line of its own
        parse_color: Returns RRGGBB, or None if a color is unknown

    Raises:
        FormulaError: The formula cannot be converted
    """
    return write_math(_LatexParser(source, is_block, parse_color).read(), is_block)
