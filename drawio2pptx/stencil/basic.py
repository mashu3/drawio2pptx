"""
Shapes that draw.io draws in code.

shapes.json and libraries.json describe them, for this version and the JavaScript version. spec/README.md explains its
format. They become stencils, so direction, colors and line width work as for stencils.
"""
import json
import math
import re
from functools import lru_cache
from pathlib import Path
from typing import Any, Dict, List, Mapping, Optional, Tuple
from xml.sax.saxutils import quoteattr

from lxml import etree as ET

from ..data.shapes import corner_radius, style_number
from .bpmn import BPMN_SHAPES, draw_bpmn_shape, draw_event
from .expression import FUNCTIONS, calculate

# Number of values after each command. The points of P and PL go on to the next command
_VALUES = {
    "M": 2, "L": 2, "Q": 4, "C": 6, "A": 6, "Z": 0, "ARC": 6, "ARCBACK": 6, "R": 4, "RR": 5, "E": 4,
    "P": 0, "PL": 0, "F": 0, "S": 0, "FS": 0, "USE": 5, "ICON": 5, "ICON1": 5, "SHADE": 1, "if": 1, "else": 0, "end": 0,
    "save": 0, "restore": 0, "dash": 1, "width": 1, "alpha": 1, "fillcolor": 1, "strokecolor": 1,
    "gradient": 3,
}
_POINT_TAGS = {
    "M": '<move x="{}" y="{}"/>', "L": '<line x="{}" y="{}"/>', "Q": '<quad x1="{}" y1="{}" x2="{}" y2="{}"/>',
    "C": '<curve x1="{}" y1="{}" x2="{}" y2="{}" x3="{}" y3="{}"/>',
}
# The most lines of a pattern
_MAX_LINES = 500
_PAINT = {"F": "<fill/>", "S": "<stroke/>", "FS": "<fillstroke/>"}


@lru_cache(maxsize=None)
def _definitions() -> Dict[str, Any]:
    files = (Path(__file__).parent / name for name in ("shapes.json", "libraries.json"))
    return {name: shape for file in files for name, shape in json.loads(file.read_text(encoding="utf-8")).items()}


def _find(name: str) -> Optional[Dict[str, Any]]:
    definition = _definitions().get(name)
    return _definitions()[definition] if isinstance(definition, str) else definition


class _Shape:
    """A shape of shapes.json with a certain size and style."""

    def __init__(self, definition: Mapping[str, Any], style: Mapping[str, str], w: float, h: float):
        self.definition = definition
        self.style = style
        absolute = style.get("absoluteArcSize") == "1"
        self.names: Dict[str, float] = {
            "w": w, "h": h, "pi": math.pi, "tan30": math.tan(math.pi / 6),
            "strokeWidth": style_number(style, "strokeWidth", 1.0),
            "rounded": float(style.get("rounded") == "1"),
            "radius": corner_radius(style, w, h) if style.get("rounded") == "1" else 0.0,
            "arc": style_number(style, "arcSize", 20.0) / 2,
        }
        self.functions = {
            **FUNCTIONS,
            "corner": lambda size: style_number(style, "arcSize", size) * (1 if absolute else min(w, h)),
        }
        self.names["corner10"] = self.functions["corner"](0) if "arcSize" in style else 10.0
        for key, default in definition.get("style", {}).items():
            self.names[key] = self._read_style(key, default)
        for key, text in definition.get("let", {}).items():
            self.names[key] = self.value(text)

    def value(self, text: str) -> float:
        return calculate(text, self.names, self.functions)

    def _read_style(self, key: str, default: Any) -> float:
        # "left": "tabPosition=left" asks whether the style has this value. "|" separates several values
        question = re.fullmatch(r"(\w+)([=~])([\w| ]+)", str(default))
        if question and question[2] == "=":
            return float(self.style.get(question[1]) in question[3].split("|"))
        if question:  # "right": "dirs~right|x" asks whether it is in a list
            words = re.split(r"[,|\s]+", self.style.get(question[1], "").lower())
            return float(any(word in words for word in question[3].split("|")))
        if str(default).endswith("=?"):  # Whether the style has any value but "none"
            return float(self.style.get(default[:-2], "none") not in ("", "none"))
        # "y": "tabHeight|15" gives a value another name and default
        source, _, other = str(default).rpartition("|")
        value = style_number(self.style, source or key, math.nan)
        return value if math.isfinite(value) else self.value(other)

    def insets(self) -> Tuple[float, float, float, float]:
        """What the label keeps free at the top, left, bottom and right."""
        text = self.definition.get("label")
        if text is None and self.style.get("boundedLbl") == "1":
            text = self.definition.get("bounded")
        if text is None:
            return (0.0, 0.0, 0.0, 0.0)
        values = text if isinstance(text, list) else text.split()
        return tuple(max(self.value(value), 0.0) for value in values)

    def _icon_name(self, template: str) -> Optional[str]:
        """Fill in values of the style, as in "mxgraph.gcp2.{prIcon|default}". None if there is no value."""
        keys = [text.partition("|") for text in re.findall(r"{(.*?)}", template)]
        values = [self.style.get(key) or default for key, _, default in keys]
        return re.sub(r"{.*?}", lambda _: values.pop(0), template) if all(values) else None

    def draw(self, dx: float = 0.0, dy: float = 0.0) -> str:
        """Return the drawing in the format of stencils, moved by dx and dy."""
        text = self.definition["draw"]
        tokens = (text if isinstance(text, str) else " ".join(text)).split()
        drawing: List[str] = []
        path: List[str] = []
        blocks: List[Tuple[bool, bool, str]] = []  # Whether the block and what is around it are drawn, and its end
        visible = True
        index = 0

        def add(tag: str) -> None:
            drawing.append(tag)

        while index < len(tokens):
            command = tokens[index]
            index += 1
            if not visible and command not in ("if", "else", "end", "SHADE"):
                continue
            values = tokens[index:index + _VALUES[command]]
            index += len(values)
            if command in ("if", "SHADE"):
                value = self.value(values[0]) if visible else 0.0
                blocks.append((visible, bool(value), "<restore/>" if command == "SHADE" and value else ""))
                visible = visible and bool(value)
                if command == "SHADE" and visible:
                    color = "#FFFFFF" if value < 0 else "#000000"
                    add(f'<save/><fillalpha alpha="{min(abs(value), 1)}"/><fillcolor color="{color}"/>')
            elif command == "else":
                around, condition, _ = blocks[-1]
                visible = around and not condition
            elif command == "end":
                visible, _, end = blocks.pop()
                add(end)
            elif command in _PAINT:
                if path:
                    add(f"<path>{''.join(path)}</path>")
                    path = []
                add(_PAINT[command])
            elif command in ("save", "restore"):
                add(f"<{command}/>")
            elif command in ("fillcolor", "strokecolor", "gradient"):
                color, _, default = values[0].partition(":")
                default = f' default="{default}"' if default else ""
                details = f' direction="{values[1]}" alpha="{self.value(values[2])}"' if command == "gradient" else ""
                add(f'<{command} color="{color}"{default}{details}/>')
            elif command == "dash":
                add(f'<dashed dashed="{int(self.value(values[0]) != 0)}"/>')
            elif command == "width":
                add(f'<strokewidth width="{self.value(values[0])}" fixed="1"/>')
            elif command == "alpha":
                add(f'<alpha alpha="{self.value(values[0])}"/>')
            elif command in ("ICON", "ICON1"):
                name = self._icon_name(values[0])
                x, y, w, h = map(self.value, values[1:])
                icon = _find(name.lower()) if name else None
                if icon is not None:
                    add(_Shape(icon, self.style, w, h).draw(dx + x, dy + y))
                elif name:
                    line = ' strokewidth="1"' if command == "ICON1" else ""
                    size = f'x="{x + dx}" y="{y + dy}" w="{w}" h="{h}"'
                    add(f"<include-shape name={quoteattr(name)} {size}{line}/>")
            elif command == "USE":
                x, y, w, h = map(self.value, values[1:])
                used = self.style.get(values[0])
                definition = _find(used.lower()) if used else _find(values[0]) or _find("box")
                if definition is not None:
                    add(_Shape(definition, self.style, w, h).draw(dx + x, dy + y))
            elif command in ("P", "PL"):
                points = []
                while index < len(tokens) and tokens[index] not in _VALUES:
                    x, y = tokens[index:index + 2]
                    points.append((self.value(x.lstrip("!")) + dx, self.value(y) + dy, x.startswith("!")))
                    index += 2
                path += self._outline(points, command == "P")
            elif command in ("R", "RR", "E"):
                x, y, w, h, *radius = map(self.value, values)
                if w > 0 and h > 0:
                    r = min(radius[0], w / 2, h / 2) if radius else 0
                    tag = "ellipse" if command == "E" else "roundrect" if r > 0 else "rect"
                    size = f' arcsize="{r / min(w, h) * 100}"' if r > 0 else ""
                    add(f'<{tag} x="{x + dx}" y="{y + dy}" w="{w}" h="{h}"{size}/>')
                else:
                    add("<path/>")
            elif command == "Z":
                path.append("<close/>")
            elif command in ("ARC", "ARCBACK"):
                path += self._arc(command == "ARCBACK", dx, dy, *map(self.value, values))
            elif command == "A":
                rx, ry, large, sweep, x, y = map(self.value, values)
                path.append(_arc_tag(rx, ry, large, sweep, x + dx, y + dy))
            else:
                numbers = [self.value(value) + (dy if i % 2 else dx) for i, value in enumerate(values)]
                path.append(_POINT_TAGS[command].format(*numbers))
        return "".join(drawing)

    def _outline(self, points: List[Tuple[float, float, bool]], close: bool) -> List[str]:
        """A line through points. Its corners are round if the style says so, except for those with "!"."""
        radius = self.names["arc"] if self.names["rounded"] else 0.0
        if not radius:
            path = [_POINT_TAGS["L" if i else "M"].format(x, y) for i, (x, y, _) in enumerate(points)]
            return path + ["<close/>"] * close
        count = len(points)
        path = []
        if not close:
            path.append(_POINT_TAGS["M"].format(*points[0][:2]))
        for i, (x, y, sharp) in enumerate(points):
            if not close and i in (0, count - 1):
                if i:
                    path.append(_POINT_TAGS["L"].format(x, y))
                continue
            ends = []
            for px, py, _ in (points[i - 1], points[(i + 1) % count]):
                distance = math.dist((x, y), (px, py))
                part = 0.0 if sharp or not distance else min(radius, distance / 2) / distance
                ends.append((x + (px - x) * part, y + (py - y) * part))
            path.append(_POINT_TAGS["L" if path else "M"].format(*ends[0]))
            if not sharp:
                path.append(_POINT_TAGS["Q"].format(x, y, *ends[1]))
        return path + ["<close/>"] * close

    @staticmethod
    def _arc(back: bool, dx: float, dy: float, *values: float) -> List[str]:
        """Part of an ellipse from one angle to another (0 to 1, clockwise from the top), or the way back."""
        x, y, rx, ry, start, end = values
        start, end = (max(0.0, min(1.0, angle)) for angle in (start, end))
        sweep = (end - start) % 1 or (1.0 if start != end else 0.0)
        angles = [start, start + sweep / 2, start + sweep]
        points = [
            (x + dx + rx * math.sin(2 * math.pi * angle), y + dy - ry * math.cos(2 * math.pi * angle))
            for angle in (angles[::-1] if back else angles)
        ]
        first = _POINT_TAGS["L" if back else "M"].format(*points[0])
        return [first] + [_arc_tag(rx, ry, 0, not back, *point) for point in points[1:]]


def _arc_tag(rx: float, ry: float, large: float, sweep: float, x: float, y: float) -> str:
    return (
        f'<arc rx="{rx}" ry="{ry}" x-axis-rotation="0" large-arc-flag="{int(large)}" '
        f'sweep-flag="{int(sweep)}" x="{x}" y="{y}"/>'
    )


def _draw_polygon(style: Mapping[str, str], w: float, h: float) -> str:
    """mxgraph.basic.polygon: a polygon or line whose points, as parts of the size, are in the style."""
    try:
        points = [(float(x) * w, float(y) * h) for x, y in json.loads(style.get("polyCoords", "[]"))]
        curves = [
            (float(curve[1]) * w, float(curve[2]) * h) if curve and curve[0] == "Q" else None
            for curve in json.loads(style.get("polyCurves", "[]"))
        ]
    except (ValueError, TypeError, IndexError, KeyError):
        return ""
    is_open = style.get("polyline", "0") not in ("0", "")
    path = ""
    for index, point in enumerate(points if is_open else points + points[:1]):
        curve = curves[index - 1] if 0 < index <= len(curves) else None
        if curve:
            path += _POINT_TAGS["Q"].format(*curve, *point)
        elif index < len(points):
            path += _POINT_TAGS["L" if index else "M"].format(*point)
    return f"<path>{path}{'' if is_open else '<close/>'}</path><fillstroke/>"


def _draw_pattern_rect(style: Mapping[str, str], w: float, h: float) -> str:
    """mxgraph.basic.patternFillRect: a rectangle with lines in it. Each of its sides can be left out."""
    pattern, step = style.get("fillStyle", "none"), style_number(style, "step", 5.0)
    slanted = step * 1.41
    lines: List[Tuple[float, float, float, float]] = []

    def add(names: Tuple[str, str], length: float, distance: float, line) -> None:
        if pattern in names and distance > 0:
            lines.extend(line(index * distance) for index in range(min(int(length / distance) + 1, _MAX_LINES)))

    add(("diag", "diagGrid"), w + h, slanted, lambda at: (max(at - h, 0), min(at, h), min(at, w), max(at - w, 0)))
    add(("diagRev", "diagGrid"), w + h, slanted, lambda at: (
        w - max(at - h, 0), min(at, h), w - min(at, w), max(at - w, 0)
    ))
    add(("vert", "grid"), w, step, lambda at: (at, 0, at, h))
    add(("hor", "grid"), h, step, lambda at: (0, at, w, at))
    point = _POINT_TAGS
    drawing = f"<rect x=\"0\" y=\"0\" w=\"{w}\" h=\"{h}\"/><fill/>"
    if lines:
        path = "".join(point["M"].format(*line[:2]) + point["L"].format(*line[2:]) for line in lines)
        color, width = quoteattr(style.get("fillStrokeColor", "#cccccc")), style_number(style, "fillStrokeWidth", 1.0)
        drawing += (
            f"<save/><strokecolor color={color}/><strokewidth width=\"{width}\" fixed=\"1\"/>"
            f"<path>{path}</path><stroke/><restore/>"
        )
    border = point["M"].format(0, 0)
    for side, x, y in (("top", w, 0), ("right", w, h), ("bottom", 0, h), ("left", 0, 0)):
        border += point["L" if style.get(side, "1") == "1" else "M"].format(x, y)
    return f"{drawing}<path>{border}</path><stroke/>"


def _draw_zigzag(style: Mapping[str, str], w: float, h: float) -> str:
    """A line that goes up and down, in waves if it is rounded."""
    rounded = style.get("rounded") == "1"
    top = style_number(style, "strokeWidth", 1.0) / (2 if rounded else 1)
    size = max(style_number(style, "size", 10.0), 5.0)
    turns = min(max(math.floor(w / size + 0.5) - 1, 1), _MAX_LINES)
    step = w / (turns + 1)
    points = [(0.0, h / 2)]
    points += [(step * (index + 0.5), h - top if index % 2 else top) for index in range(turns + 1)] + [(w, h / 2)]
    path = _POINT_TAGS["M"].format(*points[0])
    for index, ((x1, y1), (x2, y2)) in enumerate(zip(points, points[1:])):
        if not rounded:
            path += _POINT_TAGS["L"].format(x2, y2)
            continue
        dx, dy = (x2 - x1) * 0.4, (y2 - y1) * 0.4
        # It only slants where it starts and ends
        path += _POINT_TAGS["C"].format(
            x1 + dx, y1 + (0 if index else dy), x2 - dx, y2 - (0 if index < turns + 1 else dy), x2, y2,
        )
    return f'<rect x="0" y="0" w="{w}" h="{h}"/><fill/><path>{path}</path><stroke/>'


# Shapes that depend on their style in too many ways for shapes.json
_CODED = {
    "mxgraph.basic.polygon": _draw_polygon, "mxgraph.basic.patternfillrect": _draw_pattern_rect, "zigzag": _draw_zigzag,
}


def is_drawn(name: str) -> bool:
    """Whether this shape is known here."""
    return name in BPMN_SHAPES or name in _CODED or _find(name) is not None


def has_round_corners(name: str) -> bool:
    """Whether "rounded" changes the look of this shape."""
    drawing = (_find(name) or {}).get("draw", "")
    return "P " in (drawing if isinstance(drawing, str) else " ".join(drawing))


def basic_shape(name: str, style: Mapping[str, str], w: float, h: float) -> Optional[ET._Element]:
    """Return the drawing of a shape in stencil format, or None if the name is unknown."""
    if style.get("direction") in ("north", "south"):
        w, h = h, w
    definition = _find(name)
    if name in BPMN_SHAPES:
        drawing = draw_bpmn_shape(name, style, w, h)
    elif name in _CODED:
        drawing = _CODED[name](style, w, h)
    elif definition is not None:
        drawing = _Shape(definition, style, w, h).draw()
        if name.startswith("mxgraph.bpmn.task"):
            drawing += draw_event(style, (0.0, 0.0, 20.0, 20.0))
    else:
        return None
    return ET.fromstring(f'<shape w="{w}" h="{h}" strokewidth="inherit"><background>{drawing}</background></shape>')


def label_insets(name: str, style: Mapping[str, str], w: float, h: float) -> Tuple[float, float, float, float]:
    """What the label of a shape keeps free at the top, left, bottom and right."""
    definition = _find(name)
    if definition is None:
        return (0.0, 0.0, 0.0, 0.0)
    direction = style.get("direction")
    if direction in ("north", "south"):
        w, h = h, w
    top, left, bottom, right = _Shape(definition, style, w, h).insets()
    if direction == "south":
        return (left, bottom, right, top)
    if direction == "west":
        return (bottom, right, top, left)
    if direction == "north":
        return (right, top, left, bottom)
    return (top, left, bottom, right)
