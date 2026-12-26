"""
Turns chemical equations, which are the argument of \\ce, into LaTeX.
"""
import re
from typing import List, Tuple

from .mathml import FormulaError

# Arrows, and what they are with something above or below
_ARROWS = {
    "<=>>": ("rightleftharpoons", "xrightleftharpoons"), "<<=>": ("rightleftharpoons", "xrightleftharpoons"),
    "<=>": ("rightleftharpoons", "xrightleftharpoons"), "<-->": ("rightleftarrows", "xtofrom"),
    "<->": ("longleftrightarrow", "xleftrightarrow"), "->": ("longrightarrow", "xrightarrow"),
    "<-": ("longleftarrow", "xleftarrow"),
}
_BONDS = {"-": "−", "1": "−", "=": "=", "2": "=", "#": "≡", "3": "≡", "~": "---", "...": "⋯", "....": "⋯"}

_SPACE = re.compile(r"\s+")
_MATH = re.compile(r"\$([^$]*)\$")
_ARROW = re.compile("|".join(map(re.escape, _ARROWS)))
_COMMAND = re.compile(r"\\([A-Za-z]+|.)", re.DOTALL)
_AMOUNT = re.compile(r"([0-9]+)/([0-9]+)|[0-9]+(?:\.[0-9]+)?|(?!pH)[a-z](?=\s*[A-Z(\[])")
_NUMBER = re.compile(r"[0-9]+")
_LETTERS = re.compile(r"[A-Za-z]+")
_STATE = re.compile(r"\([a-z]{1,3}(?=[),])")  # Such as (aq)
_CHARGE = re.compile(r"[+-](?=\s|$|[)\],;}]|\([a-z]{1,3}\))")
_GAS_OR_SOLID = re.compile(r"[v^](?=\s|$)")
_SCRIPT = re.compile(r"[0-9]+[+-]?|[+-][0-9]*|[.*][+-]?|[A-Za-z]")
_SCRIPT_PART = re.compile(r"\$[^$]*\$|\\[A-Za-z]+|[A-Z]+[A-Za-z]*|[a-z]{2,}|\.")


def _script(content: str) -> str:
    """The content of a script. Single small letters are variables."""
    if _STATE.match(content):
        return chemistry_to_latex(content)

    def convert(match: "re.Match[str]") -> str:
        part = match.group()
        if part[0] == "$":
            return part[1:-1]
        return "\\bullet " if part == "." else part + " " if part[0] == "\\" else f"\\mathrm{{{part}}}"

    return _SCRIPT_PART.sub(convert, content)


class _ChemistryParser:
    def __init__(self, source: str):
        self.source = source
        self.position = 0
        # Scripts are pairs of _ or ^ and what is in them, all else has an empty first part
        self.parts: List[Tuple[str, str]] = []
        self.has_base = False  # Something that can have scripts is right before this
        self.is_start = True  # An amount can be here
        self.has_space = False

    def take(self, pattern: "re.Pattern[str]") -> "re.Match[str] | None":
        match = pattern.match(self.source, self.position)
        if match:
            self.position = match.end()
        return match

    def read_group(self, opening: str = "{", closing: str = "}") -> str:
        """Read what is in brackets."""
        start, depth = self.position + 1, 0
        for index in range(self.position, len(self.source)):
            char = self.source[index]
            depth += (char == opening) - (char == closing)
            if not depth:
                self.position = index + 1
                return self.source[start:index]
        raise FormulaError("A bracket is missing")

    def follows(self, char: str) -> bool:
        return self.source.startswith(char, self.position)

    def add(self, latex: str, has_base: bool = True, is_start: bool = False) -> None:
        """Add something. Spaces before it only count between two parts of the same side of an equation."""
        if self.has_space and not self.is_start and not is_start:
            self.parts.append(("", "\\ "))
        self.parts.append(("", latex))
        self.has_base, self.is_start, self.has_space = has_base, is_start, False

    def add_script(self, kind: str, content: str) -> None:
        previous = self.parts[-1][0] if self.parts and not self.has_space else ""
        if previous == kind:
            self.parts[-1] = (kind, self.parts[-1][1] + content)
            return
        # Without a base, it belongs to what follows. Other scripts are one after the other, not one above the other
        if not self.has_base and not previous:
            self.add("{}", has_base=False)
        elif previous and self.has_base:
            self.parts.append(("", "{}"))
        self.parts.append((kind, content))

    def read(self) -> str:
        while self.position < len(self.source):
            self.read_part()
        return "".join(f"{kind}{{{content}}}" if kind else content for kind, content in self.parts)

    def read_part(self) -> None:
        if self.take(_SPACE):
            self.has_space, self.has_base = True, False
            return
        math = self.take(_MATH)
        if math:
            self.add(f"{{{math.group(1)}}}")
            return
        arrow = self.take(_ARROW)
        if arrow:
            self.read_arrow(*_ARROWS[arrow.group()])
            return
        command = self.take(_COMMAND)
        if command:
            self.read_command(command.group(1))
            return
        if self.follows("{"):
            content = self.read_group()
            self.add(f"{{{content}}}" if "\\" in content else f"\\text{{{content}}}")
            return
        if not self.has_base:
            mark = self.take(_GAS_OR_SOLID)
            if mark:
                self.add("\\uparrow " if mark.group() == "^" else "\\downarrow ", has_base=False)
                return
            amount = self.take(_AMOUNT) if self.is_start or self.source[self.position] in "0123456789" else None
            if amount:
                is_fraction = amount.group(1) is not None
                self.add(f"\\tfrac{{{amount.group(1)}}}{{{amount.group(2)}}}" if is_fraction else amount.group())
                self.parts.append(("", "\\,"))
                self.take(_SPACE)
                self.has_base = False
                return
        else:
            number = self.take(_NUMBER)
            if number:
                self.add_script("_", number.group())
                return
            charge = self.take(_CHARGE)
            if charge:
                self.add_script("^", charge.group())
                return
        self.read_symbol()

    def read_arrow(self, plain: str, stretchy: str) -> None:
        labels = []
        while len(labels) < 2 and self.follows("["):
            labels.append(chemistry_to_latex(self.read_group("[", "]")))
        latex = f"\\{plain} "
        if labels:
            below = "".join(f"[{{{label}}}]" for label in labels[1:])
            latex = f"\\,\\{stretchy}{below}{{{labels[0]}}}\\,"
        self.add(latex, has_base=False, is_start=True)

    def read_command(self, name: str) -> None:
        if name == "bond":
            bond = _BONDS.get(self.read_group() if self.follows("{") else "")
            if not bond:
                raise FormulaError("Unknown bond")
            self.add(f"\\text{{{bond}}}", has_base=False)
            return
        latex = f"\\{name}"
        if _LETTERS.match(name) and not self.follows("{"):
            self.take(_SPACE)
        while self.follows("{"):
            content = self.read_group()
            latex += f"{{{chemistry_to_latex(content) if name == 'frac' else content}}}"
        self.add(latex + " ")

    def read_symbol(self) -> None:
        state = self.take(_STATE)
        if state:
            self.has_space = False
            self.add(f"\\,(\\mathrm{{{state.group()[1:]}}}")
            return
        letters = self.take(_LETTERS)
        if letters:
            self.add(f"\\mathrm{{{letters.group()}}}")
            return
        had_base, char = self.has_base, self.source[self.position]
        self.position += 1
        if char in "_^":
            if self.follows("{"):
                content = self.read_group()
            else:
                script = self.take(_SCRIPT) or self.take(_COMMAND) or self.take(_MATH)
                if not script:
                    raise FormulaError("A script is missing")
                content = script.group()
            self.add_script(char, _script(content))
        elif char in ".*" and self.source[self.position:].strip():
            self.has_space = False
            self.add("\\cdot ", has_base=False, is_start=True)
        elif char in "-=#" and had_base:
            self.add(f"\\text{{{_BONDS[char]}}}", has_base=False)
        elif char in "+-=":
            self.add(char, has_base=False, is_start=True)
        elif char in "}&%#":
            raise FormulaError(f"Misplaced {char}")
        else:
            self.add(char, has_base=char in ")]")


_QUANTITY = re.compile(r"\s*([+-]?[0-9]+(?:[.,][0-9]+)?)?(?:\s*([eE]|x\s*10\^)\{?([+-]?[0-9]+)\}?)?\s*(.*)", re.DOTALL)
_UNIT = re.compile(r"([A-Za-zµΩÅ°%]+|\\[A-Za-z]+)\s*(?:\^?\{?([+-]?[0-9]+)\}?)?")


def _units(source: str) -> str:
    """Convert units with exponents, such as mol s^-1."""
    result, position = "", 0
    while position < len(source):
        unit = _UNIT.match(source, position)
        if unit:
            position = unit.end()
            name = unit.group(1)
            result += f"{name} " if name[0] == "\\" else f"\\mathrm{{{name.replace('%', chr(92) + '%')}}}"
            result += f"^{{{unit.group(2)}}}" if unit.group(2) else ""
            continue
        char = source[position]
        position += 1
        if char.isspace() or char in "*.":
            result += "\\cdot " if char == "*" else "\\,"
        elif char in "/()":
            result += f"\\text{{{char}}}"
        else:
            raise FormulaError("Unknown unit")
    return result


def unit_to_latex(source: str) -> str:
    """Convert a number with a unit, such as 12 kJ//mol, to LaTeX."""
    number, power, exponent, rest = _QUANTITY.fullmatch(source).groups()
    parts = [number.replace(",", "{,}")] if number else []
    if exponent:
        parts.append(f"10^{{{exponent}}}")
    unit, *below = re.split(r"\s*//\s*", rest.strip())
    if len(below) > 1:
        raise FormulaError("Too many fractions")
    result = ("\\cdot " if power in ("e", "E") else "\\times ").join(parts)
    latex = f"\\tfrac{{{_units(unit)}}}{{{_units(below[0])}}}" if below else _units(unit)
    return result + ("\\," if result and latex else "") + latex


def chemistry_to_latex(source: str) -> str:
    """Convert a chemical equation, such as 2H2 + O2 -> 2H2O, to LaTeX."""
    return _ChemistryParser(source).read()
