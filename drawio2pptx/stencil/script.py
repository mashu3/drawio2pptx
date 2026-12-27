"""
Runs the small part of JavaScript that the shapes of draw.io are written in.

Scripts only see the values that they are given, never those of Python, and have to end within a number of steps.
The bodies of functions are read when they are called, so syntax that is not known here only affects one function.
"""
import math
import re
from typing import Any, Callable, Dict, List, NamedTuple, Optional, Tuple

_TOKEN_RE = re.compile(r"""
    (?P<space>\s+|//[^\n]*|/\*.*?\*/)
    |(?P<number>0[xX][\da-fA-F]+|(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?)
    |(?P<name>[A-Za-z_$][\w$]*)
    |(?P<string>"(?:[^"\\\n]|\\.)*"|'(?:[^'\\\n]|\\.)*')
    |(?P<sign>=>|>>>|<<|>>|[=!]==?|[<>]=|&&|\|\||\+\+|--|[-+*/%&|^]=|[-+*/%&|^!~<>=?:;,.(){}\[\]])
""", re.VERBOSE | re.DOTALL)
_ESCAPE_RE = re.compile(r"\\(?:u([\da-fA-F]{4})|x([\da-fA-F]{2})|(.))", re.DOTALL)
_ESCAPES = {"n": "\n", "t": "\t", "r": "\r", "b": "\b", "f": "\f", "v": "\v", "0": "\0", "\n": ""}
_CLOSING = {"(": ")", "[": "]", "{": "}"}
_PRECEDENCE = {
    "||": 1, "&&": 2, "|": 3, "^": 4, "&": 5, "==": 6, "!=": 6, "===": 6, "!==": 6, "<": 7, ">": 7, "<=": 7, ">=": 7,
    "<<": 8, ">>": 8, ">>>": 8, "+": 9, "-": 9, "*": 10, "/": 10, "%": 10,
}
_MAX_STEPS = 200_000
_MAX_LENGTH = 100_000


class ScriptError(Exception):
    """A script that cannot be read or run."""


class Token(NamedTuple):
    kind: str
    value: Any


# ---- values: None, bool, float, str, list and the objects below ----
class Object:
    """An object of a script, with what it inherits from."""

    def __init__(self, values: Optional[Dict[str, Any]] = None, parent: Optional["Object"] = None):
        self.values = values if values is not None else {}
        self.parent = parent

    def get(self, key: str) -> Any:
        owner: Optional[Object] = self
        while owner is not None:
            if key in owner.values:
                return owner.values[key]
            owner = owner.parent
        return None


class Function(Object):
    """A function, which gets "this" and its arguments."""

    def __init__(self, run: Callable[[Any, List[Any]], Any]):
        super().__init__({"prototype": Object()})
        self.run = run


def native(run: Callable[..., Any]) -> Function:
    """A function of Python that gets the arguments. Those that are missing have to have a default."""
    return Function(lambda _, args: run(*args))


def to_number(value: Any) -> float:
    if isinstance(value, (bool, float, int)):
        return float(value)
    if value is None:
        return 0.0
    if isinstance(value, str):
        try:
            text = value.strip()
            return float(int(text, 16)) if text[:2].lower() == "0x" else float(text or 0)
        except ValueError:
            pass
    return math.nan


def to_text(value: Any) -> str:
    if isinstance(value, str):
        return value
    if value is None:
        return "null"
    if isinstance(value, bool):
        return "true" if value else "false"
    if isinstance(value, (float, int)):
        if not math.isfinite(value):
            return "NaN" if math.isnan(value) else "Infinity" if value > 0 else "-Infinity"
        return str(int(value)) if value == int(value) and abs(value) < 1e21 else repr(value)
    if isinstance(value, list):
        return _join(value)
    return "[object Object]"


def _join(items: List[Any], separator: Any = ",", *_: Any) -> str:
    """Arrays may contain the same one many times, so the length is checked while the text grows."""
    between, texts, length = to_text(separator), [], 0
    for item in items:
        texts.append("" if item is None else to_text(item))
        length += len(texts[-1]) + len(between)
        if length > _MAX_LENGTH:
            raise ScriptError("text too long")
    return between.join(texts)


def is_true(value: Any) -> bool:
    if isinstance(value, float):
        return value != 0 and not math.isnan(value)
    return bool(value) if value is None or isinstance(value, (bool, str)) else True


def _is_same(a: Any, b: Any) -> bool:
    if isinstance(a, (list, Object)) or isinstance(b, (list, Object)):
        return a is b
    return type(a) is type(b) and a == b


def _is_equal(a: Any, b: Any) -> bool:
    if type(a) is type(b) or a is None or b is None:
        return _is_same(a, b)
    if isinstance(a, (list, Object)):
        a = to_text(a)
    if isinstance(b, (list, Object)):
        b = to_text(b)
    return a == b if isinstance(a, str) and isinstance(b, str) else to_number(a) == to_number(b)


def _is_less(a: Any, b: Any) -> bool:
    return a < b if isinstance(a, str) and isinstance(b, str) else to_number(a) < to_number(b)


def _is_at_most(a: Any, b: Any) -> bool:
    return a <= b if isinstance(a, str) and isinstance(b, str) else to_number(a) <= to_number(b)


def _add(a: Any, b: Any) -> Any:
    if isinstance(a, (str, list, Object)) or isinstance(b, (str, list, Object)):
        text = to_text(a) + to_text(b)
        if len(text) > _MAX_LENGTH:
            raise ScriptError("text too long")
        return text
    return to_number(a) + to_number(b)


def _divide(a: Any, b: Any) -> float:
    a, b = to_number(a), to_number(b)
    if b:
        return a / b
    return math.nan if not a or math.isnan(a) or math.isnan(b) else math.copysign(math.inf, a) * math.copysign(1, b)


def _remainder(a: Any, b: Any) -> float:
    a, b = to_number(a), to_number(b)
    return math.fmod(a, b) if b and math.isfinite(a) and not math.isnan(b) else math.nan


def _to_int(value: Any) -> int:
    number = to_number(value)
    if not math.isfinite(number):
        return 0
    bits = int(number) & 0xFFFFFFFF
    return bits - (1 << 32) if bits & 0x80000000 else bits


_OPERATORS: Dict[str, Callable[[Any, Any], Any]] = {
    "+": _add, "-": lambda a, b: to_number(a) - to_number(b), "*": lambda a, b: to_number(a) * to_number(b),
    "/": _divide, "%": _remainder,
    "===": _is_same, "!==": lambda a, b: not _is_same(a, b), "==": _is_equal, "!=": lambda a, b: not _is_equal(a, b),
    "<": _is_less, ">": lambda a, b: _is_less(b, a), "<=": _is_at_most, ">=": lambda a, b: _is_at_most(b, a),
    "&": lambda a, b: float(_to_int(a) & _to_int(b)), "|": lambda a, b: float(_to_int(a) | _to_int(b)),
    "^": lambda a, b: float(_to_int(a) ^ _to_int(b)),
    "<<": lambda a, b: float(_to_int(_to_int(a) << (_to_int(b) & 31))),
    ">>": lambda a, b: float(_to_int(a) >> (_to_int(b) & 31)),
    ">>>": lambda a, b: float((_to_int(a) & 0xFFFFFFFF) >> (_to_int(b) & 31)),
}


# ---- members of text and arrays ----
def _index(value: Any, default: int, length: int) -> int:
    """A position in a text or array. Negative ones count from the end."""
    number = to_number(value) if value is not None else float(default)
    if math.isnan(number):
        return 0
    position = int(max(-length, min(length, number)))
    return position + length if position < 0 else position


def _slice(items: Any, start: Any = None, end: Any = None) -> Any:
    length = len(items)
    return items[_index(start, 0, length):_index(end, length, length)]


def _substring(text: str, start: Any = None, end: Any = None) -> str:
    ends = (start, len(text) if end is None else end)
    first, last = sorted(_index(max(to_number(value), 0.0), 0, len(text)) for value in ends)
    return text[first:last]


def _substr(text: str, start: Any = None, length: Any = None) -> str:
    first = _index(start, 0, len(text))
    return text[first:] if length is None else text[first:first + int(max(to_number(length), 0))]


def _char_at(text: str, index: Any = None) -> str:
    position = to_number(index)
    return text[int(position)] if 0 <= position < len(text) else ""


def _split(text: str, separator: Any = None) -> List[str]:
    if separator is None:
        return [text]
    return text.split(to_text(separator)) if separator != "" else list(text)


def _push(items: List[Any], *values: Any) -> float:
    if len(items) + len(values) > _MAX_LENGTH:
        raise ScriptError("array too long")
    items.extend(values)
    return float(len(items))


def _concat(items: List[Any], *others: Any) -> List[Any]:
    result = list(items)
    for other in others:
        _push(result, *(other if isinstance(other, list) else [other]))
    return result


def _find_item(items: List[Any], item: Any = None) -> float:
    return next((float(index) for index, other in enumerate(items) if _is_same(item, other)), -1.0)


_TEXT_METHODS: Dict[str, Callable[..., Any]] = {
    "charAt": _char_at, "substring": _substring, "substr": _substr, "slice": _slice, "split": _split,
    "toString": lambda text, *_: text, "trim": lambda text, *_: text.strip(),
    "toLowerCase": lambda text, *_: text.lower(), "toUpperCase": lambda text, *_: text.upper(),
    "indexOf": lambda text, part=None, *_: float(text.find(to_text(part))),
    "charCodeAt": lambda text, index=None: float(ord(_char_at(text, index))) if _char_at(text, index) else math.nan,
    "startsWith": lambda text, part=None, *_: text.startswith(to_text(part)),
    "endsWith": lambda text, part=None, *_: text.endswith(to_text(part)),
}
_LIST_METHODS: Dict[str, Callable[..., Any]] = {
    "push": _push, "slice": _slice, "indexOf": _find_item, "toString": lambda items, *_: to_text(items),
    "pop": lambda items, *_: items.pop() if items else None,
    "concat": _concat, "join": _join,
}


def _to_position(key: Any) -> int:
    """The index that a key stands for, or -1."""
    number = to_number(key) if key is not None else math.nan
    return int(number) if number >= 0 and math.isfinite(number) and number == int(number) else -1


def call(function: Any, this: Any, args: List[Any]) -> Any:
    if not isinstance(function, Function):
        raise ScriptError("not a function")
    return function.run(this, args)


def construct(function: Any, args: List[Any]) -> Any:
    """Create an object, as "new" does."""
    if not isinstance(function, Function):
        raise ScriptError("not a constructor")
    prototype = function.values.get("prototype")
    result = Object(parent=prototype if isinstance(prototype, Object) else None)
    returned = function.run(result, args)
    return returned if isinstance(returned, (Object, list)) else result


def get_member(owner: Any, key: Any) -> Any:
    if isinstance(owner, Object):
        name = to_text(key)
        value = owner.get(name)
        if value is not None:
            return value
        if isinstance(owner, Function):
            if name == "call":
                return Function(lambda _, args: owner.run(args[0] if args else None, args[1:]))
            if name == "apply":
                return Function(lambda _, args: owner.run(
                    args[0] if args else None, list(args[1]) if len(args) > 1 and isinstance(args[1], list) else [],
                ))
        if name == "hasOwnProperty":
            return Function(lambda _, args: bool(args) and to_text(args[0]) in owner.values)
        return None
    if isinstance(owner, (str, list)):
        if key == "length":
            return float(len(owner))
        method = (_TEXT_METHODS if isinstance(owner, str) else _LIST_METHODS).get(key) if isinstance(key, str) else None
        if method is not None:
            return Function(lambda _, args: method(owner, *args))
        position = _to_position(key)
        return owner[position] if 0 <= position < len(owner) else None
    if isinstance(owner, (float, bool)):
        if key == "toString":
            return Function(lambda *_: to_text(owner))
        if key == "toFixed":
            return Function(lambda _, args: f"{to_number(owner):.{min(int(to_number(args[0] if args else 0)), 20)}f}")
        return None
    raise ScriptError(f"no value to read '{to_text(key)}' from")


def set_member(owner: Any, key: Any, value: Any) -> None:
    if isinstance(owner, Object):
        owner.values[to_text(key)] = value
    elif isinstance(owner, list):
        position = _to_position(key)
        if not 0 <= position < _MAX_LENGTH:
            raise ScriptError("not a position in an array")
        owner.extend([None] * (position + 1 - len(owner)))
        owner[position] = value
    else:
        raise ScriptError(f"no object to set '{to_text(key)}' of")


# ---- scopes and what can be assigned to ----
class Scope:
    """The variables of a function, and of what is around it."""

    def __init__(self, values: Dict[str, Any], parent: Optional["Scope"], this: Any = None):
        self.values = values
        self.parent = parent
        self.this = this

    def find(self, name: str) -> Optional["Scope"]:
        scope: Optional[Scope] = self
        while scope is not None and name not in scope.values:
            scope = scope.parent
        return scope


Expression = Callable[[Scope], Any]
Statement = Callable[[Scope], Optional[Tuple[str, Any]]]  # Returns how it left the code around it


class _Name:
    def __init__(self, name: str):
        self.name = name

    def __call__(self, scope: Scope) -> Any:
        owner = scope.find(self.name)
        if owner is None:
            raise ScriptError(f"unknown name '{self.name}'")
        return owner.values[self.name]

    def set(self, scope: Scope, value: Any) -> None:
        (scope.find(self.name) or scope).values[self.name] = value


class _Member:
    def __init__(self, owner: Expression, key: Expression):
        self.owner = owner
        self.key = key

    def __call__(self, scope: Scope) -> Any:
        return get_member(self.owner(scope), self.key(scope))

    def set(self, scope: Scope, value: Any) -> None:
        set_member(self.owner(scope), self.key(scope), value)


# ---- reading ----
def _read_text(literal: str) -> str:
    def replace(match) -> str:
        code = match[1] or match[2]
        return chr(int(code, 16)) if code else _ESCAPES.get(match[3], match[3])

    return _ESCAPE_RE.sub(replace, literal[1:-1])


def _tokenize(text: str) -> List[Token]:
    tokens = []
    position = 0
    while position < len(text):
        match = _TOKEN_RE.match(text, position)
        if match is None:
            raise ScriptError(f"cannot read {text[position:position + 20]!r}")
        position = match.end()
        kind, value = match.lastgroup, match[0]
        if kind == "number":
            tokens.append(Token(kind, float(int(value, 16)) if value[:2] in ("0x", "0X") else float(value)))
        elif kind == "string":
            tokens.append(Token(kind, _read_text(value)))
        elif kind != "space":
            tokens.append(Token(kind, value))
    return tokens


def _match_brackets(tokens: List[Token]) -> Dict[int, int]:
    """The position of the closing bracket for each opening one."""
    result = {}
    opened: List[int] = []
    for index, (kind, value) in enumerate(tokens):
        if kind != "sign":
            continue
        if value in _CLOSING:
            opened.append(index)
        elif value in (")", "]", "}"):
            if not opened or _CLOSING[tokens[opened[-1]].value] != value:
                raise ScriptError("brackets do not match")
            result[opened.pop()] = index
    if opened:
        raise ScriptError("brackets do not match")
    return result


class Machine:
    """Runs scripts, which share their variables."""

    def __init__(self, names: Dict[str, Any]):
        self.scope = Scope(names, None)
        self.steps = 0

    def start(self) -> None:
        """Allow the next part to use the full number of steps."""
        self.steps = 0

    def step(self) -> None:
        self.steps += 1
        if self.steps > _MAX_STEPS:
            raise ScriptError("too many steps")

    def run(self, text: str) -> None:
        """Run a script. Statements that fail are skipped, so that the others still count."""
        tokens = _tokenize(text)
        reader = _Reader(self, tokens, _match_brackets(tokens), 0, len(tokens))
        while not reader.at_end():
            start = reader.index
            self.start()
            try:
                statement = reader.statement()
            except (ScriptError, RecursionError):
                reader.skip_statement(start)
                continue
            for name in reader.variables:
                self.scope.values.setdefault(name, None)
            try:
                statement(self.scope)
            except (ScriptError, ArithmeticError, RecursionError, TypeError, ValueError):
                pass


class _Reader:
    """Turns tokens into functions that run them."""

    def __init__(
        self, machine: Machine, tokens: List[Token], brackets: Dict[int, int], index: int, end: int,
        variables: Optional[Dict[str, Any]] = None,
    ):
        # The variables of the function, which exist from its start
        self.variables: Dict[str, Any] = variables if variables is not None else {}
        self.machine = machine
        self.tokens = tokens
        self.brackets = brackets
        self.index = index
        self.end = end

    # ---- tokens ----
    def at_end(self) -> bool:
        return self.index >= self.end

    def _is(self, *signs: str) -> bool:
        """Whether the next token is one of these signs or words."""
        return self.index < self.end and self.tokens[self.index].kind in ("sign", "name") \
            and self.tokens[self.index].value in signs

    def _accept(self, *signs: str) -> bool:
        found = self._is(*signs)
        self.index += found
        return found

    def _expect(self, sign: str) -> None:
        if not self._accept(sign):
            found = self.tokens[self.index].value if not self.at_end() else "the end"
            raise ScriptError(f"expected {sign!r} instead of {found!r}")

    def _next(self) -> Token:
        if self.at_end():
            raise ScriptError("the script ends too early")
        self.index += 1
        return self.tokens[self.index - 1]

    def _name(self) -> str:
        kind, value = self._next()
        if kind != "name":
            raise ScriptError(f"expected a name instead of {value!r}")
        return value

    def skip_statement(self, start: int) -> None:
        """Go on after the statement that begins at this token."""
        self.index = start
        while not self.at_end():
            value = self.tokens[self.index]
            self.index = self.brackets.get(self.index, self.index) + 1
            is_block = self.tokens[start].value in ("function", "if", "for")
            if value == ("sign", ";") or value == ("sign", "{") and is_block:
                return

    # ---- statements ----
    def block(self) -> Statement:
        """Read the rest of the tokens as statements."""
        statements = []
        while not self.at_end():
            statements.append(self.statement())
        # Functions can be called before they are defined
        statements.sort(key=lambda statement: not getattr(statement, "is_function", False))

        def run(scope: Scope) -> Optional[Tuple[str, Any]]:
            for statement in statements:
                result = statement(scope)
                if result is not None:
                    return result
            return None

        return run

    def _inner(self) -> "_Reader":
        """A reader for what is between the next brackets. This one goes on after them."""
        opening = self.index
        closing = self.brackets.get(opening)
        if closing is None:
            raise ScriptError(f"expected a bracket instead of {self._next().value!r}")
        self.index = closing + 1
        return _Reader(self.machine, self.tokens, self.brackets, opening + 1, closing, self.variables)

    def statement(self) -> Statement:
        if self._is("{"):
            return self._inner().block()
        if self._accept(";"):
            return lambda scope: None
        if self._is("function"):
            self.index += 1
            name = self._name()
            create = self._function()

            def define(scope: Scope) -> None:
                scope.values[name] = create(scope)

            define.is_function = True
            return define
        if self.tokens[self.index].kind == "name":
            read = getattr(self, "_read_" + self.tokens[self.index].value, None)
            if read is not None:
                self.index += 1
                return read()
        expression = self.expression()
        self._accept(";")

        def run(scope: Scope) -> None:
            expression(scope)

        return run

    def _declare(self) -> Statement:
        declared = []
        while True:
            name = self._name()
            self.variables[name] = None
            declared.append((name, self.assignment() if self._accept("=") else None))
            if not self._accept(","):
                break

        def run(scope: Scope) -> None:
            for name, value in declared:
                if value is not None:
                    scope.values[name] = value(scope)

        return run

    def _read_var(self) -> Statement:
        result = self._declare()
        self._accept(";")
        return result

    _read_let = _read_const = _read_var

    def _read_if(self) -> Statement:
        condition = self._inner().expression()
        then = self.statement()
        other = self.statement() if self._accept("else") else None

        def run(scope: Scope) -> Optional[Tuple[str, Any]]:
            if is_true(condition(scope)):
                return then(scope)
            return other(scope) if other else None

        return run

    def _loop(
        self, condition: Optional[Expression], body: Statement, update: Optional[Expression] = None,
        first: bool = False,
    ) -> Statement:
        """A loop. "first" says that the body runs before the condition."""
        machine = self.machine

        def run(scope: Scope) -> Optional[Tuple[str, Any]]:
            skip = first
            while skip or condition is None or is_true(condition(scope)):
                skip = False
                machine.step()
                result = body(scope)
                if result is not None and result[0] == "break":
                    break
                if result is not None and result[0] == "return":
                    return result
                if update is not None:
                    update(scope)
            return None

        return run

    def _read_for(self) -> Statement:
        head = self._inner()
        begin = head.index
        if head._accept("var", "let", "const") and not head.at_end():
            self.variables[to_text(head.tokens[head.index].value)] = None
        if head.index + 1 < head.end and head.tokens[head.index + 1] in (("name", "in"), ("name", "of")):
            return self._for_each(head)
        head.index = begin
        first: Statement = head.statement() if not head._accept(";") else lambda scope: None
        condition = None if head._is(";") else head.expression()
        head._expect(";")
        update = None if head.at_end() else head.expression()
        loop = self._loop(condition, self.statement(), update)

        def run(scope: Scope) -> Optional[Tuple[str, Any]]:
            first(scope)
            return loop(scope)

        return run

    def _for_each(self, head: "_Reader") -> Statement:
        name = head._name()
        takes_keys = head._name() == "in"
        source = head.expression()
        body = self.statement()

        def run(scope: Scope) -> Optional[Tuple[str, Any]]:
            items = source(scope)
            if takes_keys:
                items = [str(i) for i in range(len(items))] if isinstance(items, list) else getattr(items, "values", ())
            for item in list(items or ()):
                self.machine.step()
                scope.values[name] = item
                result = body(scope)
                if result is not None and result[0] == "break":
                    break
                if result is not None and result[0] == "return":
                    return result
            return None

        return run

    def _read_while(self) -> Statement:
        condition = self._inner().expression()
        return self._loop(condition, self.statement())

    def _read_do(self) -> Statement:
        body = self.statement()
        self._expect("while")
        condition = self._inner().expression()
        self._accept(";")
        return self._loop(condition, body, first=True)

    def _read_switch(self) -> Statement:
        subject = self._inner().expression()
        inner = self._inner()
        cases: List[Tuple[Optional[Expression], List[Statement]]] = []
        while not inner.at_end():
            if inner._accept("default"):
                cases.append((None, []))
            else:
                inner._expect("case")
                cases.append((inner.expression(), []))
            inner._expect(":")
            while not inner.at_end() and not inner._is("case", "default"):
                cases[-1][1].append(inner.statement())

        def run(scope: Scope) -> Optional[Tuple[str, Any]]:
            value = subject(scope)
            start = next((i for i, (test, _) in enumerate(cases) if test and _is_same(value, test(scope))), None)
            if start is None:
                start = next((i for i, (test, _) in enumerate(cases) if test is None), len(cases))
            for _, statements in cases[start:]:
                for statement in statements:
                    result = statement(scope)
                    if result is not None:
                        return None if result[0] == "break" else result
            return None

        return run

    def _read_try(self) -> Statement:
        body = self._inner().block()
        name, handler, final = None, None, None
        if self._accept("catch"):
            if self._is("("):
                name = self._inner()._name()
            handler = self._inner().block()
        if self._accept("finally"):
            final = self._inner().block()

        def run(scope: Scope) -> Optional[Tuple[str, Any]]:
            try:
                result = body(scope)
            except ScriptError as e:
                if name:
                    scope.values[name] = Object({"message": str(e)})
                result = handler(scope) if handler else None
            return (final(scope) if final else None) or result

        return run

    def _read_throw(self) -> Statement:
        value = self.expression()
        self._accept(";")

        def run(scope: Scope) -> None:
            raise ScriptError(to_text(value(scope)))

        return run

    def _read_return(self) -> Statement:
        value = None if self.at_end() or self._is(";") else self.expression()
        self._accept(";")
        return lambda scope: ("return", value(scope) if value else None)

    def _read_break(self) -> Statement:
        self._accept(";")
        return lambda scope: ("break", None)

    def _read_continue(self) -> Statement:
        self._accept(";")
        return lambda scope: ("continue", None)

    # ---- expressions ----
    def expression(self) -> Expression:
        parts = [self.assignment()]
        while self._accept(","):
            parts.append(self.assignment())
        if len(parts) == 1:
            return parts[0]

        def run(scope: Scope) -> Any:
            for part in parts:
                value = part(scope)
            return value

        return run

    def assignment(self) -> Expression:
        if self._is_arrow():
            return self._arrow()
        target = self._condition()
        if not self._is("=", "+=", "-=", "*=", "/=", "%=", "&=", "|=", "^="):
            return target
        sign = self._next().value[:-1]
        if not isinstance(target, (_Name, _Member)):
            raise ScriptError("cannot assign to this")
        value = self.assignment()
        operator = _OPERATORS[sign] if sign else None

        def run(scope: Scope) -> Any:
            result = operator(target(scope), value(scope)) if operator else value(scope)
            target.set(scope, result)
            return result

        return run

    def _condition(self) -> Expression:
        condition = self._binary(1)
        if not self._accept("?"):
            return condition
        then = self.assignment()
        self._expect(":")
        other = self.assignment()
        return lambda scope: then(scope) if is_true(condition(scope)) else other(scope)

    def _binary(self, lowest: int) -> Expression:
        left = self._unary()
        while not self.at_end():
            kind, sign = self.tokens[self.index]
            precedence = _PRECEDENCE.get(sign, 0) if kind == "sign" else 0
            if precedence < lowest or not precedence:
                break
            self.index += 1
            left = self._combine(sign, left, self._binary(precedence + 1))
        return left

    @staticmethod
    def _combine(sign: str, left: Expression, right: Expression) -> Expression:
        if sign in ("&&", "||"):
            def run(scope: Scope) -> Any:
                value = left(scope)
                return value if is_true(value) == (sign == "||") else right(scope)

            return run
        operator = _OPERATORS[sign]
        return lambda scope: operator(left(scope), right(scope))

    def _unary(self) -> Expression:
        if self._is("++", "--"):
            change = 1.0 if self._next().value == "++" else -1.0
            return self._change(self._unary(), change, True)
        if self._is("-", "+", "!", "~", "typeof", "void"):
            sign = self._next().value
            value = self._unary()
            if sign == "-":
                return lambda scope: -to_number(value(scope))
            if sign == "+":
                return lambda scope: to_number(value(scope))
            if sign == "!":
                return lambda scope: not is_true(value(scope))
            if sign == "~":
                return lambda scope: float(~_to_int(value(scope)))
            return (lambda scope: _type_of(value(scope))) if sign == "typeof" else lambda scope: None
        value = self._postfix()
        if self._is("++", "--"):
            return self._change(value, 1.0 if self._next().value == "++" else -1.0, False)
        return value

    @staticmethod
    def _change(target: Expression, change: float, returns_new: bool) -> Expression:
        if not isinstance(target, (_Name, _Member)):
            raise ScriptError("cannot change this")

        def run(scope: Scope) -> float:
            old = to_number(target(scope))
            target.set(scope, old + change)
            return old + change if returns_new else old

        return run

    def _postfix(self) -> Expression:
        value = self._new() if self._accept("new") else self._primary()
        while True:
            if self._is(".", "["):
                value = self._member(value)
            elif self._is("("):
                value = self._call(value, self._arguments())
            else:
                return value

    def _member(self, owner: Expression) -> _Member:
        if self._accept("."):
            key = self._name()
            return _Member(owner, lambda scope: key)
        return _Member(owner, self._inner().expression())

    def _arguments(self) -> List[Expression]:
        inner = self._inner()
        result = []
        while not inner.at_end():
            result.append(inner.assignment())
            if not inner.at_end():
                inner._expect(",")
        return result

    def _call(self, function: Expression, args: List[Expression]) -> Expression:
        machine = self.machine

        def run(scope: Scope) -> Any:
            machine.step()
            if isinstance(function, _Member):
                this = function.owner(scope)
                called = get_member(this, function.key(scope))
            else:
                this, called = None, function(scope)
            return call(called, this, [arg(scope) for arg in args])

        return run

    def _new(self) -> Expression:
        function = self._primary()
        while self._is(".", "["):
            function = self._member(function)
        args = self._arguments() if self._is("(") else []
        return lambda scope: construct(function(scope), [arg(scope) for arg in args])

    def _primary(self) -> Expression:
        if self._is("("):
            return self._group()
        if self._is("["):
            items = self._arguments()
            return lambda scope: [item(scope) for item in items]
        if self._is("{"):
            return self._object()
        kind, value = self._next()
        if kind in ("number", "string"):
            return lambda scope: value
        if kind != "name":
            raise ScriptError(f"unexpected {value!r}")
        if value == "function":
            if not self._is("("):
                self.index += 1  # Its name
            return self._function()
        if value == "this":
            return lambda scope: scope.this
        constants = {"null": None, "undefined": None, "true": True, "false": False}
        constants.update({"NaN": math.nan, "Infinity": math.inf})
        if value in constants:
            constant = constants[value]
            return lambda scope: constant
        return _Name(value)

    def _group(self) -> Expression:
        return self._inner().expression()

    def _object(self) -> Expression:
        inner = self._inner()
        members = []
        while not inner.at_end():
            kind, key = inner._next()
            if kind == "sign":
                raise ScriptError(f"unexpected {key!r}")
            if inner._is("("):
                members.append((to_text(key), inner._function()))
            elif inner.at_end() or inner._is(","):
                members.append((key, _Name(key)))
            else:
                inner._expect(":")
                members.append((to_text(key), inner.assignment()))
            if not inner.at_end():
                inner._expect(",")
        return lambda scope: Object({key: value(scope) for key, value in members})

    def _is_arrow(self) -> bool:
        if self.at_end():
            return False
        after = self.brackets[self.index] + 1 if self._is("(") else self.index + 1
        return after < self.end and self.tokens[after] == ("sign", "=>")

    def _arrow(self) -> Expression:
        if self._is("("):
            names = self._inner()._parameters()
        else:
            names = [self._name()]
        self._expect("=>")
        if self._is("{"):
            return self._create_function(names, self._inner(), keeps_this=True)
        value = self.assignment()
        return self._create_function(names, None, lambda scope: ("return", value(scope)), keeps_this=True)

    def _parameters(self) -> List[str]:
        names = []
        while not self.at_end():
            names.append(self._name())
            if not self.at_end():
                self._expect(",")
        return names

    def _function(self) -> Expression:
        """Read the parameters and find the body of a function."""
        return self._create_function(self._inner()._parameters(), self._inner())

    def _create_function(
        self, names: List[str], body: Optional["_Reader"], run_body: Optional[Statement] = None,
        keeps_this: bool = False,
    ) -> Expression:
        machine = self.machine
        variables: Dict[str, Any] = {}

        def create(scope: Scope) -> Function:
            def run(this: Any, args: List[Any]) -> Any:
                nonlocal run_body
                if run_body is None:
                    run_body = _Reader(machine, body.tokens, body.brackets, body.index, body.end, variables).block()
                machine.step()
                values = dict(variables)
                values.update(zip(names, args + [None] * (len(names) - len(args))))
                values["arguments"] = args
                result = run_body(Scope(values, scope, scope.this if keeps_this else this))
                return result[1] if result is not None and result[0] == "return" else None

            return Function(run)

        return create


def _type_of(value: Any) -> str:
    if value is None:
        return "undefined"
    names = ((bool, "boolean"), (float, "number"), (str, "string"), (Function, "function"))
    return next((name for kind, name in names if isinstance(value, kind)), "object")
