"""
Facts about the shapes of draw.io: names, defaults, and the PowerPoint shapes that look the same.
"""
from typing import Dict, Mapping, Optional, Tuple

from ..numbers import parse_number

# Short names for shapes that draw.io can name in more than one way
SHAPE_NAMES: Dict[str, str] = {
    # Basic shapes
    "rect": "rectangle",
    "rectangle": "rectangle",
    "square": "rectangle",
    "ellipse": "ellipse",
    "circle": "ellipse",
    "line": "line",
    "mxgraph.bpmn.swimlane": "swimlane",
    # mxgraph.basic shapes
    "mxgraph.basic.pentagon": "pentagon",
    "mxgraph.basic.octagon2": "octagon",
    "mxgraph.basic.acute_triangle": "isosceles_triangle",
    "mxgraph.basic.orthogonal_triangle": "right_triangle",
    "mxgraph.basic.4_point_star_2": "4_point_star",
    "mxgraph.basic.star": "5_point_star",
    "mxgraph.basic.6_point_star": "6_point_star",
    "mxgraph.basic.8_point_star": "8_point_star",
    "mxgraph.basic.smiley": "smiley",
    # mxgraph.flowchart shapes
    "mxgraph.flowchart.decision": "decision",
    "mxgraph.flowchart.process": "process",
    # Arrows (as vertex shapes)
    "mxgraph.arrows2.arrow": "right_arrow",
}

# PowerPoint shapes (names of DrawingML) for the shapes of draw.io
_PRESETS: Dict[str, str] = {
    # Basic shapes
    "ellipse": "ellipse",
    "circle": "ellipse",
    "rect": "rect",
    "rectangle": "rect",
    "square": "rect",
    "line": "line",
    "mxgraph.bpmn.swimlane": "swimlane",
    "rhombus": "diamond",
    "parallelogram": "parallelogram",
    "trapezoid": "trapezoid",
    "step": "chevron",
    # 3D shapes
    "cylinder3": "can",
    "cylinder": "can",
    # Flowchart shapes
    "process": "roundRect",
    "decision": "flowChartDecision",
    # Polygon shapes
    "hexagon": "hexagon",
    "pentagon": "pentagon",
    "octagon": "octagon",
    # Triangle shapes
    "isosceles_triangle": "triangle",
    "right_triangle": "rtTriangle",
    # Star shapes
    "4_point_star": "star4",
    "5_point_star": "star5",
    # Arrows (vertex shapes)
    "right_arrow": "rightArrow",
}

# Shapes without a PowerPoint counterpart that do look like a rectangle
RECTANGULAR_SHAPES = frozenset({"", "label", "text", "swimlane", "group", "image", "icon", "table", "tablerow"})

_NO_COLORS = {"fillColor": "none", "strokeColor": "none", "gradientColor": "none"}
# What the named styles of draw.io mean, e.g. in "text;html=1", unless something after them says otherwise
NAMED_STYLES: Dict[str, Dict[str, str]] = {
    "ellipse": {"shape": "ellipse", "perimeter": "ellipsePerimeter"},
    "rhombus": {"shape": "rhombus", "perimeter": "rhombusPerimeter"},
    "triangle": {"shape": "triangle", "perimeter": "trianglePerimeter"},
    "text": {**_NO_COLORS, "align": "left", "verticalAlign": "top"},
    "image": {
        "shape": "image", "verticalAlign": "top", "verticalLabelPosition": "bottom", "labelBackgroundColor": "default",
    },
    "label": {
        "align": "left", "verticalAlign": "middle", "spacingLeft": "52", "fontStyle": "1",
        "imageWidth": "42", "imageHeight": "42", "rounded": "1",
    },
    "edgeLabel": {
        **_NO_COLORS, "align": "left", "verticalAlign": "top", "fontSize": "11", "labelBackgroundColor": "default",
    },
    "swimlane": {"shape": "swimlane", "fontStyle": "1"},
    "group": {**_NO_COLORS, "verticalAlign": "top"},
    "line": {"shape": "line", "strokeWidth": "4", "verticalAlign": "top", "spacingTop": "8", "labelBackgroundColor": "default"},
    "arrow": {"shape": "arrow", "edgeStyle": "none"},
    "fancy": {"shadow": "1", "glass": "1"},
}
NAMED_STYLES["icon"] = {
    **NAMED_STYLES["label"], "align": "center", "imageAlign": "center", "verticalLabelPosition": "bottom",
    "verticalAlign": "top", "spacing": "0", "spacingLeft": "0", "spacingTop": "6", "fontStyle": "0",
    "imageWidth": "48", "imageHeight": "48", "labelBackgroundColor": "default",
}
NAMED_STYLES["roundImage"] = {**NAMED_STYLES["image"], "perimeter": "ellipsePerimeter"}
NAMED_STYLES["rhombusImage"] = {**NAMED_STYLES["image"], "perimeter": "rhombusPerimeter"}
# Each name of a color stands for a gradient, fill and line, and a glass effect and shadow unless it starts with "plain-"
for _name, _gradient, _fill, _stroke in (
    ("gray", "#B3B3B3", "#F5F5F5", "#666666"),
    ("blue", "#7EA6E0", "#DAE8FC", "#6C8EBF"),
    ("green", "#97D077", "#D5E8D4", "#82B366"),
    ("turquoise", "#67AB9F", "#D5E8D4", "#6A9153"),
    ("yellow", "#FFD966", "#FFF2CC", "#D6B656"),
    ("orange", "#FFA500", "#FFCD28", "#D79B00"),
    ("red", "#EA6B66", "#F8CECC", "#B85450"),
    ("pink", "#B5739D", "#E6D0DE", "#996185"),
    ("purple", "#8C6C9C", "#E1D5E7", "#9673A6"),
):
    _colors = {"gradientColor": _gradient, "fillColor": _fill, "strokeColor": _stroke}
    NAMED_STYLES[f"plain-{_name}"] = _colors
    NAMED_STYLES[_name] = {**NAMED_STYLES["fancy"], **_colors}
# What the style of a connector has if it does not say something else
EDGE_DEFAULTS: Dict[str, str] = {"fontSize": "11", "labelBackgroundColor": "default"}
# A style that starts with ";" does without any defaults
WITHOUT_DEFAULTS: Dict[str, str] = {"fillColor": "none", "strokeColor": "none", "endArrow": "none"}

# Sizes (px, or a fraction of the height for documents) that draw.io uses if the style has none
_SIZES: Dict[str, Dict[str, float]] = {
    "swimlane": {"startSize": 23.0},
    "table": {"startSize": 40.0},
    "tablerow": {"startSize": 40.0},
    "umllifeline": {"size": 40.0},
    "callout": {"size": 30.0, "position": 0.5, "position2": 0.5, "base": 20.0},
    "cylinder3": {"size": 15.0},
    "document": {"size": 0.3},
}

# How far the slanted sides reach into a shape: the default and the largest value, as fractions of its width
_SLANTS: Dict[str, Tuple[float, float]] = {
    "parallelogram": (0.2, 1.0),
    "trapezoid": (0.2, 0.5),
    "hexagon": (0.25, 0.5),
    "step": (0.2, 1.0),
}
_FIXED_SLANT = 20.0  # Default (px) if the style has fixedSize=1


def find_preset(shape_type: Optional[str]) -> Optional[str]:
    """Return the PowerPoint shape for a draw.io shape type, or None if there is none."""
    return _PRESETS.get((shape_type or "").lower())


def style_number(style: Mapping[str, str], key: str, default: float) -> float:
    """Return a number of a style, or the default if it is missing or broken."""
    value = parse_number(style.get(key))
    return default if value is None else value


def shape_size(shape_type: str, style: Mapping[str, str], key: str) -> float:
    """Return a size of a shape: the one in its style or the default of draw.io."""
    return style_number(style, key, _SIZES[shape_type][key])


def slant_size(shape_type: str, style: Mapping[str, str], w: float) -> Optional[float]:
    """How far (px) the slanted sides of a shape reach into it, or None if it has none."""
    if shape_type not in _SLANTS:
        return None
    default, most = _SLANTS[shape_type]
    if style.get("fixedSize", "0") != "0":
        return max(0.0, min(w * most, style_number(style, "size", _FIXED_SLANT)))
    return w * max(0.0, min(most, style_number(style, "size", default)))


def corner_radius(style: Mapping[str, str], w: float, h: float) -> float:
    """Radius (px) of the corners of a rounded rectangle."""
    if style.get("absoluteArcSize") == "1":
        radius = style_number(style, "arcSize", 20.0) / 2
    else:
        radius = min(w, h) * style_number(style, "arcSize", 15.0) / 100
    return max(0.0, min(radius, w / 2, h / 2))


_LEAST_ROUND_TITLE = 20.0  # The size of a title that swimlaneCorners=1 goes by if it is smaller


def swimlane_radius(style: Mapping[str, str], w: float, h: float, title: float) -> float:
    """Radius (px) of the corners of a rounded swimlane, which depends on the size of its title."""
    length = w if style.get("horizontal", "1") == "0" else h
    title = min(title, length)
    is_absolute = style.get("absoluteArcSize") == "1"
    has_corners = style.get("swimlaneCorners") == "1"
    if is_absolute:
        radius = min(style_number(style, "arcSize", 20.0) / 2, w / 2, h / 2)
    else:
        size = max(title, min(_LEAST_ROUND_TITLE, w / 3, h / 3)) if has_corners else title
        radius = size * style_number(style, "arcSize", 15.0) / 100 * 3
    return max(0.0, min(radius, length - title, length / 2 if has_corners else title))
