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
    "mxgraph.flowchart.data": "data",
    "mxgraph.flowchart.document": "flowchart_document",
    "mxgraph.flowchart.process": "process",
    "mxgraph.flowchart.predefined_process": "predefined_process",
    "mxgraph.flowchart.paper_tape": "flowchart_tape",
    "mxgraph.flowchart.manual_input": "manual_input",
    "mxgraph.flowchart.extract": "extract",
    "mxgraph.flowchart.merge_or_storage": "merge",
    # Arrows (as vertex shapes)
    "mxgraph.arrows2.arrow": "right_arrow",
    # mxgraph.infographic: 3D shaded cube -> PowerPoint 3D box (cuboid)
    "mxgraph.infographic.shadedcube": "shaded_cube",
}

# Shapes that draw.io can also name without "shape="
UNPREFIXED_SHAPES = frozenset({
    "rhombus", "process", "triangle", "hexagon", "cloud", "cylinder", "actor", "doubleellipse", "swimlane",
})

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
    "cloud": "cloud",
    "trapezoid": "trapezoid",
    "step": "chevron",
    # 3D shapes
    "cylinder3": "can",
    "cylinder": "can",
    "shaded_cube": "cube",
    # Flowchart shapes
    "flowchart_document": "flowChartDocument",
    "flowchart_tape": "flowChartPunchedTape",
    "data": "flowChartInputOutput",
    "data_storage": "flowChartOnlineStorage",
    "data-storage": "flowChartOnlineStorage",
    "internal_storage": "flowChartInternalStorage",
    "internal-storage": "flowChartInternalStorage",
    "process": "flowChartProcess",
    "predefined_process": "flowChartPredefinedProcess",
    "predefined-process": "flowChartPredefinedProcess",
    "decision": "flowChartDecision",
    "manual_input": "flowChartManualInput",
    "extract": "flowChartExtract",
    "merge": "flowChartMerge",
    "merge_or_storage": "flowChartMerge",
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
    "6_point_star": "star6",
    "8_point_star": "star8",
    # Smiley face
    "smiley": "smileyFace",
    # Arrows (vertex shapes)
    "right_arrow": "rightArrow",
}

# Shapes without a PowerPoint counterpart that do look like a rectangle
RECTANGULAR_SHAPES = frozenset({"", "label", "text", "swimlane", "group", "image", "icon", "table", "tablerow"})

# What the named styles of draw.io mean, e.g. in "text;html=1", unless the style says otherwise
NAMED_STYLES: Dict[str, Dict[str, str]] = {
    "text": {"align": "left", "verticalAlign": "top"},
    "image": {
        "shape": "image", "verticalAlign": "top", "verticalLabelPosition": "bottom", "labelBackgroundColor": "default",
    },
    "label": {
        "align": "left", "verticalAlign": "middle", "spacingLeft": "52", "fontStyle": "1",
        "imageWidth": "42", "imageHeight": "42", "rounded": "1",
    },
    "edgeLabel": {"align": "left", "verticalAlign": "top", "fontSize": "11", "labelBackgroundColor": "default"},
    "swimlane": {"fontStyle": "1"},
}
# What the style of a connector has if it does not say something else
EDGE_DEFAULTS: Dict[str, str] = {"fontSize": "11", "labelBackgroundColor": "default"}

# Sizes (px, or a fraction of the height for documents) that draw.io uses if the style has none
_SIZES: Dict[str, Dict[str, float]] = {
    "swimlane": {"startSize": 23.0},
    "table": {"startSize": 40.0},
    "tablerow": {"startSize": 40.0},
    "umllifeline": {"size": 40.0},
    "callout": {"size": 30.0},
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
