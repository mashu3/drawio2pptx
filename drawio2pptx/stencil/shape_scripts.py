"""
Draws shapes with the scripts of draw.io.

draw.io draws the shapes of some libraries in code. The scripts are downloaded like the stencils, and script.py runs
them with what they need of draw.io: a canvas, the style of the shape and a few helper functions.
"""
import math
import re
from itertools import takewhile
from typing import Any, Callable, Dict, List, Mapping, Optional, Tuple
from urllib.parse import unquote

from lxml import etree as ET

from ..data.shapes import corner_radius
from ..fonts import text_width
from ..model.intermediate import SHAPE_FILL, SHAPE_STROKE, Gradient, Label, VectorPart
from .basic import basic_shape, is_drawn
from .canvas import Canvas, hex_color, merge
from .drawing import include_stencil, swap_sides
from .script import (
    Function, Machine, Object, ScriptError, call, construct, get_member, is_true, native, to_number, to_text,
)

FindStencil = Callable[[str], Optional[ET._Element]]
DrawnShape = Tuple[List[VectorPart], List[Label]]

# Where draw.io keeps the scripts of its shape libraries
_FILES = {
    "mxgraph.android": "mxAndroid", "mxgraph.aws3d": "mxAWS3D", "mxgraph.bootstrap": "mxBootstrap",
    "mxgraph.cisco_safe": "mxCiscoSafe", "mxgraph.electrical": "mxElectrical", "mxgraph.er": "er/mxER",
    "mxgraph.floorplan": "mxFloorplan", "mxgraph.gmdl": "mxGmdl", "mxgraph.ios": "mockup/mxMockupiOS",
    "mxgraph.ios7ui": "ios7/mxIOS7Ui", "mxgraph.lean_mapping": "mxLeanMap",
    "mxgraph.mockup.buttons": "mockup/mxMockupButtons", "mxgraph.mockup.containers": "mockup/mxMockupContainers",
    "mxgraph.mockup.forms": "mockup/mxMockupForms", "mxgraph.mockup.graphics": "mockup/mxMockupGraphics",
    "mxgraph.mockup.markup": "mockup/mxMockupMarkup", "mxgraph.mockup.misc": "mockup/mxMockupMisc",
    "mxgraph.mockup.navigation": "mockup/mxMockupNavigation", "mxgraph.mockup.text": "mockup/mxMockupText",
    "mxgraph.pid2inst": "pid2/mxPidInstruments", "mxgraph.pid2misc": "pid2/mxPidMisc",
    "mxgraph.pid2valves": "pid2/mxPidValves", "mxgraph.rackgeneral": "rack/mxRack", "mxgraph.sysml": "mxSysML",
}
_CONSTANTS = {
    "NONE": "none", "ALIGN_LEFT": "left", "ALIGN_CENTER": "center", "ALIGN_RIGHT": "right", "ALIGN_TOP": "top",
    "ALIGN_MIDDLE": "middle", "ALIGN_BOTTOM": "bottom", "DIRECTION_NORTH": "north", "DIRECTION_SOUTH": "south",
    "DIRECTION_EAST": "east", "DIRECTION_WEST": "west", "DEFAULT_FONTSIZE": 11.0, "DEFAULT_FONTFAMILY": "Helvetica",
    "FONT_BOLD": 1.0, "FONT_ITALIC": 2.0, "FONT_UNDERLINE": 4.0, "FONT_STRIKETHROUGH": 8.0, "LINE_HEIGHT": 1.2,
    "RECTANGLE_ROUNDING_FACTOR": 0.15, "LINE_ARCSIZE": 20.0,
    **{f"STYLE_{key.upper()}": key for key in (
        "fillColor", "strokeColor", "fontColor", "fontSize", "fontFamily", "fontStyle", "strokeWidth", "dashed",
        "gradientColor", "opacity", "rounded", "arcSize", "direction", "align", "verticalAlign", "shape", "shadow",
        "startSize", "endSize", "horizontal", "flipH", "flipV", "rotation", "spacing",
    )},
    "STYLE_TEXTCOLOR": "textColor", "STYLE_VERTICAL_ALIGN": "verticalAlign",
}
_NUMBER_RE = re.compile(r"\s*[-+]?(?:\d+\.?\d*(?:[eE][-+]?\d+)?|\.\d+(?:[eE][-+]?\d+)?)")
_INTEGER_RE = re.compile(r"\s*([-+]?)(0x)?([\da-z]*)")
_COLOR_RE = re.compile(r"(?:rgba?|hsla?)\([^)]+\)|#[\da-f]{3,8}|[a-z-]+", re.IGNORECASE)


def find_script(shape_type: str) -> Optional[str]:
    """The script that may contain a shape, without its extension."""
    parts = shape_type.split(".")
    return _FILES.get(".".join(parts[:2])) or _FILES.get(".".join(parts[:3]))


def _read_style_value(value: str) -> Any:
    """draw.io reads numbers in styles as numbers."""
    number = to_number(value) if value.strip() and "0x" not in value.lower() else math.nan
    return number if math.isfinite(number) else value


def _parse_float(value: Any = None, *_: Any) -> float:
    match = _NUMBER_RE.match(to_text(value))
    return float(match[0]) if match else math.nan


def _parse_int(value: Any = None, radix: Any = None, *_: Any) -> float:
    match = _INTEGER_RE.match(to_text(value).lower())
    sign, prefix, digits = match.groups()
    base = int(to_number(radix)) or (16 if prefix else 10)
    if prefix and base != 16:
        return 0.0
    digits = "".join(takewhile(lambda digit: int(digit, 36) < base, digits))
    return (-1.0 if sign == "-" else 1.0) * int(digits, base) if digits and 2 <= base <= 36 else math.nan


def _get_value(style: Any = None, key: Any = None, default: Any = None, *_: Any) -> Any:
    value = get_member(style, key) if style is not None else None
    return default if value is None else value


def _measure(text: Any = "", size: Any = None, *_: Any) -> Object:
    font_size = to_number(size) if size is not None else _CONSTANTS["DEFAULT_FONTSIZE"]
    lines = to_text(text).split("\n")
    return Object({
        "x": 0.0, "y": 0.0, "width": max(text_width(line, font_size) for line in lines),
        "height": font_size * 1.2 * len(lines),
    })


def _extend(function: Any = None, parent: Any = None, *_: Any) -> None:
    prototype = get_member(parent, "prototype")
    if not isinstance(function, Function) or not isinstance(prototype, Object):
        raise ScriptError("not a class")
    function.values["prototype"] = Object({"constructor": function}, prototype)


def _for_each(items: Any = None, function: Any = None, *_: Any) -> None:
    for index, item in enumerate(items if isinstance(items, list) else []):
        call(function, None, [item, float(index)])


def _clone(value: Any = None, *_: Any) -> Any:
    return Object(dict(value.values), value.parent) if isinstance(value, Object) else value


def _numeric(run: Callable[..., float]) -> Function:
    """A function of numbers, whose result is not a number if it has none."""
    def calculate(*args: Any) -> float:
        numbers = [to_number(arg) for arg in args]
        if any(math.isnan(number) for number in numbers):
            return math.nan
        try:
            return float(run(*numbers))
        except (ValueError, ArithmeticError, TypeError):
            return math.nan

    return native(calculate)


def _create_math() -> Object:
    names = ("sin", "cos", "tan", "asin", "acos", "atan", "atan2", "sqrt", "exp", "log", "ceil", "floor")
    return Object({
        **{name: _numeric(getattr(math, name)) for name in names},
        "abs": _numeric(abs), "pow": _numeric(math.pow), "round": _numeric(lambda value: math.floor(value + 0.5)),
        "min": _numeric(lambda *values: min(values, default=math.inf)),
        "max": _numeric(lambda *values: max(values, default=-math.inf)),
        "PI": math.pi, "E": math.e, "SQRT2": math.sqrt(2),
        "SQRT1_2": math.sqrt(0.5),
    })


def _create_array(*args: Any) -> List[Any]:
    if len(args) != 1 or not isinstance(args[0], float):
        return list(args)
    if not 0 <= args[0] <= 10_000:
        raise ScriptError("array too long")
    return [None] * int(args[0])


# ---- the classes that shapes are based on ----
def _paint_box(this: Any, args: List[Any]) -> None:
    for name in ("paintBackground", "paintForeground"):
        call(get_member(this, name), this, args)


def _paint_with_path(this: Any, args: List[Any]) -> None:
    """How shapes are painted that only describe their path."""
    canvas, x, y, w, h = args[:5]
    call(get_member(canvas, "translate"), canvas, [x, y])
    call(get_member(canvas, "begin"), canvas, [])
    call(get_member(this, "redrawPath"), this, [canvas, x, y, w, h])
    call(get_member(canvas, "fillAndStroke"), canvas, [])


def _get_arc_size(this: Any, args: List[Any]) -> float:
    style = get_member(this, "style")
    values = {key: to_text(value) for key, value in style.values.items()} if isinstance(style, Object) else {}
    return corner_radius(values, *(to_number(arg) for arg in args[:2]))


def _turn(this: Any, args: List[Any]) -> None:
    if args and isinstance(args[0], ScriptCanvas):
        args[0].turn(get_member(this, "direction"))


_TURN = Function(_turn)


def _create_classes() -> Dict[str, Any]:
    nothing = Function(lambda this, args: None)
    shape = Function(lambda this, args: None)
    shape.values["prototype"] = Object({
        "paintVertexShape": Function(_paint_box), "paintBackground": nothing, "paintForeground": nothing,
        "getArcSize": Function(_get_arc_size), "updateTransform": _TURN, "getConstraints": nothing,
    })
    classes = {"mxShape": shape}
    for name in ("mxActor", "mxCylinder", "mxArrow", "mxArrowConnector", "mxEllipse", "mxRectangleShape", "mxLabel"):
        classes[name] = Function(lambda this, args: None)
        _extend(classes[name], shape)
    classes["mxActor"].values["prototype"].values["paintVertexShape"] = Function(_paint_with_path)

    def create_point(this: Any, args: List[Any]) -> None:
        this.values.update(zip(("x", "y"), args))

    def create_rectangle(this: Any, args: List[Any]) -> None:
        this.values.update(zip(("x", "y", "width", "height"), args))

    classes["mxPoint"] = Function(create_point)
    classes["mxRectangle"] = Function(create_rectangle)
    classes["mxConnectionConstraint"] = nothing
    return classes


class _Shapes(Object):
    """All shapes by their name: those of scripts, and the others that are drawn without PowerPoint shapes."""

    def get(self, key: str) -> Any:
        if key not in self.values and is_drawn(key.lower()):
            def paint(_: Any, args: List[Any]) -> None:
                if args and isinstance(args[0], ScriptCanvas):
                    args[0].draw_basic_shape(key.lower(), *map(to_number, args[1:5]))

            function = Function(lambda this, args: None)
            function.values["prototype"] = Object({"paintVertexShape": Function(paint), "updateTransform": _TURN})
            self.values[key] = function
        return self.values.get(key)


class ShapeScripts:
    """The shapes that scripts have defined."""

    def __init__(self) -> None:
        self.shapes: Dict[str, Function] = {}
        self._renderer = Object({"registerShape": native(self._register), "defaultShapes": _Shapes()})
        self._stencils = Object()
        self._seed = 1
        math_object = _create_math()
        math_object.values["random"] = native(self._random)
        utils = {
            "extend": _extend, "getValue": _get_value, "getColorValue": _get_value,
            "getNumber": lambda *args: to_number(_get_value(*args)), "getSizeForString": _measure,
            "safeDecodeURIComponent": lambda text=None, *_: unquote(to_text(text)), "clone": _clone,
            "forEach": _for_each, "htmlEntities": lambda text=None, *_: to_text(text),
            "trim": lambda text=None, *_: to_text(text).strip(),
            "parseColorList": lambda text=None, *_: _COLOR_RE.findall(to_text(text)),
            "bind": lambda this=None, function=None, *_: Function(lambda _, args: call(function, this, args)),
        }
        self._machine = Machine({
            **_create_classes(), "Math": math_object, "mxConstants": Object(dict(_CONSTANTS)),
            "mxUtils": Object({name: native(run) for name, run in utils.items()}),
            "mxCellRenderer": self._renderer, "mxStencilRegistry": self._stencils,
            "parseFloat": native(_parse_float), "parseInt": native(_parse_int),
            "isNaN": native(lambda value=None, *_: math.isnan(to_number(value) if value is not None else math.nan)),
            "Number": native(lambda value=None, *_: to_number(value)), "Array": native(_create_array),
            "String": native(lambda value="", *_: to_text(value)),
        })
        self._machine.scope.values["String"].values["fromCharCode"] = native(
            lambda *codes: "".join(chr(int(to_number(code)) & 0xFFFF) for code in codes)
        )

    def _random(self, *_: Any) -> float:
        """The same numbers for every drawing, and in all versions."""
        self._seed = self._seed * 16807 % 2147483647
        return self._seed / 2147483647

    def _register(self, name: Any = None, function: Any = None, *_: Any) -> None:
        if isinstance(name, str) and isinstance(function, Function):
            self.shapes[name.lower()] = function
            self._renderer.values["defaultShapes"].values[name] = function

    def load(self, text: str) -> None:
        """Run a script, which registers its shapes."""
        self._machine.run(text)

    def draw(
        self, name: str, style: Mapping[str, str], w: float, h: float, find: FindStencil, label: str = "",
        parent_style: Optional[Mapping[str, str]] = None,
    ) -> DrawnShape:
        """Draw a shape. "find" returns the stencils that it uses. Raises ScriptError if its script fails."""
        canvas = Canvas(style, 0.0, 0.0, w, h)
        values = Object({
            "fillColor": "#ffffff", "strokeColor": "#000000", "fontColor": "#000000", "fontSize": 12.0,
            "fontFamily": "Helvetica", "align": "center", "verticalAlign": "middle",
            **{key: _read_style_value(value) for key, value in style.items() if value != "default"},
        })
        self._stencils.values["getStencil"] = native(lambda icon=None, *_: _wrap_stencil(find(to_text(icon))))
        self._machine.start()
        self._seed = 1
        try:
            shape = construct(self.shapes[name], [])
            parent = None if parent_style is None else Object({
                "style": Object({key: _read_style_value(value) for key, value in parent_style.items()}),
            })
            model = Object({"getParent": native(lambda *_: None)})
            view = Object({
                "getState": native(lambda *_: parent),
                "graph": Object({"getLabel": native(lambda *_: label), "model": model}),
            })
            # Without a line width in the style, the one that the script gave to the shape
            stroke_width = to_number(get_member(shape, "strokewidth"))
            if "strokeWidth" in style or not math.isfinite(stroke_width) or stroke_width <= 0:
                stroke_width = canvas.state.stroke_width
            canvas.state.stroke_width = stroke_width
            shape.values.update({
                "style": values, "state": Object({"style": values, "view": view, "cell": Object()}),
                "fill": values.values["fillColor"], "stroke": values.values["strokeColor"],
                "strokewidth": stroke_width, "scale": 1.0, "opacity": 100.0,
                "bounds": Object({"x": 0.0, "y": 0.0, "width": w, "height": h}),
            })
            args = [ScriptCanvas(canvas, style), canvas.x, canvas.y, canvas.w, canvas.h]
            call(get_member(shape, "paintVertexShape"), shape, args)
        except (ArithmeticError, RecursionError, TypeError, ValueError) as e:
            raise ScriptError(str(e)) from e
        return merge(canvas.parts, 0.0, 0.0, w, h), canvas.texts


def _wrap_stencil(stencil: Optional[ET._Element]) -> Optional[Object]:
    if stencil is None:
        return None

    def draw(
        canvas: Any = None, shape: Any = None, x: Any = 0.0, y: Any = 0.0, w: Any = 0.0, h: Any = 0.0, *_: Any,
    ) -> None:
        if isinstance(canvas, ScriptCanvas):
            bounds = tuple(map(to_number, (x, y, w, h)))
            style = get_member(shape, "style") if isinstance(shape, Object) else None
            if _get_value(style, "direction") in ("north", "south"):
                bounds = swap_sides(bounds)
            canvas.draw_stencil(stencil, *bounds)

    return Object({"drawShape": native(draw)})


class ScriptCanvas(Object):
    """The canvas that scripts draw on."""

    def __init__(self, canvas: Canvas, style: Mapping[str, str]):
        super().__init__()
        self._canvas = canvas
        self._style = style
        self._has_path = False
        for name in dir(self):
            if name.startswith("_js_"):
                self.values[name[4:]] = native(getattr(self, name))

    def _point(self, x: Any, y: Any) -> Tuple[float, float]:
        point = (to_number(x) + self._canvas.state.dx, to_number(y) + self._canvas.state.dy)
        if not all(map(math.isfinite, point)):
            raise ScriptError("not a position")
        return point

    def draw_stencil(self, stencil: ET._Element, x: float, y: float, w: float, h: float) -> None:
        direction = self._canvas.state.direction
        if direction in ("north", "south"):  # The size is the one before the turn
            x, y, w, h = swap_sides((x, y, w, h))
        include_stencil(self._canvas, stencil, (*self._point(x, y), w, h), {}, direction=direction)

    def draw_basic_shape(self, name: str, x: float, y: float, w: float, h: float) -> None:
        """Draw a shape that is not from a script."""
        direction = self._canvas.state.direction
        size = (h, w) if direction in ("north", "south") else (w, h)
        stencil = basic_shape(name, {**self._style, "direction": direction}, *size)
        if stencil is not None:
            self.draw_stencil(stencil, x, y, w, h)

    def turn(self, direction: Any) -> None:
        self._canvas.state.direction = direction if isinstance(direction, str) else ""

    # ---- paths ----
    def _js_translate(self, dx: Any, dy: Any, *_: Any) -> None:
        self._canvas.state.dx, self._canvas.state.dy = self._point(dx, dy)

    # What is painted is gone. Lines without a new "begin" are not drawn
    def _js_begin(self, *_: Any) -> None:
        self._canvas.begin()
        self._canvas.move(0.0, 0.0)
        self._has_path = True

    def _js_close(self, *_: Any) -> None:
        if self._has_path:
            self._canvas.close()

    def _js_moveTo(self, x: Any, y: Any, *_: Any) -> None:
        if self._has_path:
            self._canvas.move(*self._point(x, y))

    def _js_lineTo(self, x: Any, y: Any, *_: Any) -> None:
        if self._has_path:
            self._canvas.line(*self._point(x, y))

    def _js_quadTo(self, x1: Any, y1: Any, x: Any, y: Any, *_: Any) -> None:
        if self._has_path:
            self._canvas.quad(*self._point(x1, y1), *self._point(x, y))

    def _js_curveTo(self, x1: Any, y1: Any, x2: Any, y2: Any, x: Any, y: Any, *_: Any) -> None:
        if self._has_path:
            self._canvas.curve(*self._point(x1, y1), *self._point(x2, y2), *self._point(x, y))

    def _js_arcTo(self, rx: Any, ry: Any, angle: Any, large: Any, sweep: Any, x: Any, y: Any, *_: Any) -> None:
        if self._has_path:
            self._canvas.arc(
                to_number(rx), to_number(ry), to_number(angle), is_true(large), is_true(sweep), *self._point(x, y)
            )

    def _js_rect(self, x: Any, y: Any, w: Any, h: Any, *_: Any) -> None:
        self._has_path = False
        self._canvas.rect(*self._point(x, y), *_size(w, h))

    def _js_roundrect(self, x: Any, y: Any, w: Any, h: Any, dx: Any = 0.0, dy: Any = 0.0, *_: Any) -> None:
        self._has_path = False
        self._canvas.round_rect(*self._point(x, y), *_size(w, h), *_size(dx, dy))

    def _js_ellipse(self, x: Any, y: Any, w: Any, h: Any, *_: Any) -> None:
        self._has_path = False
        self._canvas.ellipse(*self._point(x, y), *_size(w, h))

    # ---- painting ----
    def _paint(self, use_fill: bool, use_stroke: bool) -> None:
        self._canvas.paint(use_fill, use_stroke)
        self._has_path = False

    def _js_fill(self, *_: Any) -> None:
        self._paint(True, False)

    def _js_stroke(self, *_: Any) -> None:
        self._paint(False, True)

    def _js_fillAndStroke(self, *_: Any) -> None:
        self._paint(True, True)

    def _js_text(
        self, x: Any, y: Any, w: Any = 0.0, h: Any = 0.0, text: Any = "", align: Any = None, valign: Any = None,
        wrap: Any = None, form: Any = None, overflow: Any = None, clip: Any = None, rotation: Any = 0.0, *_: Any,
    ) -> None:
        self._canvas.text(
            to_text(text) if text is not None else "", *self._point(x, y), align or "left", valign or "top",
            turn if math.isfinite(turn := to_number(rotation)) else 0.0,
        )

    # ---- the state ----
    def _js_save(self, *_: Any) -> None:
        self._canvas.save()

    def _js_restore(self, *_: Any) -> None:
        self._canvas.restore()

    def _color(self, value: Any, key: str, symbol: str) -> Optional[str]:
        # The color of the shape itself keeps its name, because the loader knows more formats
        if value is None or value == "none":
            return None
        if value == self._style.get(key) and not (key == "fillColor" and self._style.get("gradientColor")):
            return symbol
        return hex_color(to_text(value))

    def _js_setFillColor(self, value: Any = None, *_: Any) -> None:
        self._canvas.state.fill = self._color(value, "fillColor", SHAPE_FILL)
        self._canvas.state.gradient = None

    def _js_setStrokeColor(self, value: Any = None, *_: Any) -> None:
        self._canvas.state.stroke = self._color(value, "strokeColor", SHAPE_STROKE)

    # Like in draw.io, the gradient covers what is painted with it and not the given rectangle
    def _js_setGradient(
        self, color1: Any, color2: Any, _x: Any = None, _y: Any = None, _w: Any = None, _h: Any = None,
        direction: Any = None, alpha1: Any = 1.0, alpha2: Any = 1.0, *_: Any,
    ) -> None:
        state, end = self._canvas.state, hex_color(to_text(color2))
        state.fill = self._color(color1, "fillColor", SHAPE_FILL)
        state.gradient = None
        if state.fill is None or end is None:
            return
        direction = direction if direction in ("north", "east", "west") else "south"
        state.gradient = Gradient(end, direction, start_opacity=_limit(alpha1), end_opacity=_limit(alpha2))

    def _js_setStrokeWidth(self, value: Any = 1.0, *_: Any) -> None:
        width = to_number(value)
        self._canvas.state.stroke_width = width if math.isfinite(width) else 1.0

    def _js_setDashed(self, value: Any = None, *_: Any) -> None:
        self._canvas.state.dashed = is_true(value) and value != "0"

    def _js_setAlpha(self, value: Any = 1.0, *_: Any) -> None:
        self._canvas.set_alpha(_limit(value))

    def _js_setFillAlpha(self, value: Any = 1.0, *_: Any) -> None:
        self._canvas.state.fill_alpha = _limit(value)

    def _js_setStrokeAlpha(self, value: Any = 1.0, *_: Any) -> None:
        self._canvas.state.stroke_alpha = _limit(value)

    def _js_setFontColor(self, value: Any = None, *_: Any) -> None:
        self._canvas.state.font_color = hex_color(to_text(value))

    def _js_setFontSize(self, value: Any = None, *_: Any) -> None:
        self._canvas.state.font_size = to_number(value)

    def _js_setFontStyle(self, value: Any = 0.0, *_: Any) -> None:
        self._canvas.state.font_style = int(to_number(value))

    def _js_setFontFamily(self, value: Any = None, *_: Any) -> None:
        self._canvas.state.font_family = to_text(value).split(",")[0] if value else None

    # What parts do not have settings for
    def _ignore(self, *_: Any) -> None:
        pass

    _js_end = _js_setShadow = _js_setLineJoin = _js_setLineCap = _js_setMiterLimit = _js_setDashPattern = _ignore
    _js_setFontBackgroundColor = _js_setFontBorderColor = _js_setShadowColor = _js_setShadowAlpha = _ignore
    _js_setShadowOffset = _js_setFillStyle = _js_setLink = _js_setTitle = _ignore


def _limit(alpha: Any) -> float:
    value = to_number(alpha)
    return max(0.0, min(1.0, value)) if math.isfinite(value) else 1.0


def _size(w: Any, h: Any) -> Tuple[float, float]:
    size = max(to_number(w), 0.0), max(to_number(h), 0.0)
    if not all(map(math.isfinite, size)):
        raise ScriptError("not a size")
    return size
