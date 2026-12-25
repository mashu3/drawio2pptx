"""
Calculates the sizes in shapes.json, such as "min(w, h)/2".
"""
import math
import re
from typing import Callable, Dict, List, Mapping

_TOKEN_RE = re.compile(r"\d*\.?\d+|[A-Za-z_]\w*|[<>]=?|==|[-+*/(),]")

FUNCTIONS: Dict[str, Callable[..., float]] = {
    "min": min,
    "max": max,
    "abs": abs,
    "sin": math.sin,
    "cos": math.cos,
    "tan": math.tan,
    "sqrt": lambda x: math.sqrt(max(x, 0.0)),
    "floor": math.floor,
    "round": lambda x: math.floor(x + 0.5),
    "if": lambda condition, yes, no: yes if condition else no,
    "clamp": lambda value, most: max(0.0, min(most, value)),  # A size that has to fit
}
_COMPARISONS: Dict[str, Callable[[float, float], bool]] = {
    "<": lambda a, b: a < b, ">": lambda a, b: a > b,
    "<=": lambda a, b: a <= b, ">=": lambda a, b: a >= b, "==": lambda a, b: a == b,
}


class _Parser:
    def __init__(self, text: str, names: Mapping[str, float], functions: Mapping[str, Callable[..., float]]):
        self.tokens: List[str] = _TOKEN_RE.findall(text)[::-1]
        self.names = names
        self.functions = functions

    def _peek(self) -> str:
        return self.tokens[-1] if self.tokens else ""

    def comparison(self) -> float:
        value = self._sum()
        if self._peek() in _COMPARISONS:
            return float(_COMPARISONS[self.tokens.pop()](value, self._sum()))
        return value

    def _sum(self) -> float:
        value = self._product()
        while self._peek() in ("+", "-"):
            value += self._product() if self.tokens.pop() == "+" else -self._product()
        return value

    def _product(self) -> float:
        value = self._atom()
        while self._peek() in ("*", "/"):
            if self.tokens.pop() == "*":
                value *= self._atom()
            else:
                divisor = self._atom()
                value = value / divisor if divisor else 0.0
        return value

    def _atom(self) -> float:
        token = self.tokens.pop()
        if token == "-":
            return -self._atom()
        if token == "+":
            return self._atom()
        if token == "(":
            value = self.comparison()
            self.tokens.pop()
            return value
        if self._peek() == "(" and token in self.functions:
            arguments = []
            while self.tokens.pop() != ")":  # Skips the opening bracket and commas
                arguments.append(self.comparison())
            return float(self.functions[token](*arguments))
        return self.names[token] if token in self.names else float(token)


def calculate(
    text: str, names: Mapping[str, float], functions: Mapping[str, Callable[..., float]] = FUNCTIONS
) -> float:
    """Return the value of an expression. Dividing by zero gives zero."""
    return _Parser(text, names, functions).comparison()
