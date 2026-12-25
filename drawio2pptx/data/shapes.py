"""
Facts about the shapes of draw.io: names, defaults, and the PowerPoint shapes that look the same.
"""
from typing import Dict, Mapping, Optional

# Short names for shapes that draw.io can name in more than one way
SHAPE_NAMES: Dict[str, str] = {
    # Basic shapes
    "rect": "rectangle",
    "rectangle": "rectangle",
    "square": "rectangle",
    "ellipse": "ellipse",
    "circle": "ellipse",
    "line": "line",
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
    "mxgraph.flowchart.document": "document",
    "mxgraph.flowchart.process": "process",
    "mxgraph.flowchart.predefined_process": "predefinedprocess",
    "mxgraph.flowchart.paper_tape": "tape",
    "mxgraph.flowchart.manual_input": "manualinput",
    "mxgraph.flowchart.extract": "extract",
    "mxgraph.flowchart.merge_or_storage": "merge",
    # mxgraph.bpmn shapes (gateways are typically diamond-shaped)
    "mxgraph.bpmn.shape": "rhombus",
    # Arrows (as vertex shapes)
    "mxgraph.arrows2.arrow": "right_arrow",
    # diagrams.net "Stylised Arrow" is closer to PPTX's notched block arrow than a plain right arrow.
    "mxgraph.arrows2.stylisedarrow": "notched_right_arrow",
    # mxgraph.infographic: 3D shaded cube -> PowerPoint 3D box (cuboid)
    "mxgraph.infographic.shadedcube": "cube",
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
    "rhombus": "diamond",
    "parallelogram": "parallelogram",
    "cloud": "cloud",
    "trapezoid": "trapezoid",
    "step": "chevron",
    # 3D shapes
    "cylinder3": "can",
    "cylinder": "can",
    "cube": "cube",
    # Flowchart shapes
    "document": "flowChartDocument",
    "tape": "flowChartPunchedTape",
    "data": "flowChartInputOutput",
    "datastorage": "flowChartOnlineStorage",
    "data_storage": "flowChartOnlineStorage",
    "data-storage": "flowChartOnlineStorage",
    "internalstorage": "flowChartInternalStorage",
    "internal_storage": "flowChartInternalStorage",
    "internal-storage": "flowChartInternalStorage",
    "process": "flowChartProcess",
    "predefinedprocess": "flowChartPredefinedProcess",
    "predefined_process": "flowChartPredefinedProcess",
    "predefined-process": "flowChartPredefinedProcess",
    "decision": "flowChartDecision",
    "manualinput": "flowChartManualInput",
    "manual_input": "flowChartManualInput",
    "extract": "flowChartExtract",
    "merge": "flowChartMerge",
    "merge_or_storage": "flowChartMerge",
    # Off-page connector (draw.io: offPageConnector; PowerPoint: Flowchart Off-page connector)
    "offpageconnector": "flowChartOffpageConnector",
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
    "notched_right_arrow": "notchedRightArrow",
}

# Shapes without a PowerPoint counterpart that do look like a rectangle
RECTANGULAR_SHAPES = frozenset({"", "label", "text", "swimlane", "group", "image", "icon", "table", "tablerow"})

# What the named styles of draw.io mean, e.g. in "text;html=1", unless the style says otherwise
NAMED_STYLES: Dict[str, Dict[str, str]] = {
    "text": {"align": "left", "verticalAlign": "top"},
    "image": {"shape": "image", "verticalAlign": "top", "verticalLabelPosition": "bottom"},
    "label": {
        "align": "left", "verticalAlign": "middle", "spacingLeft": "52", "fontStyle": "1",
        "imageWidth": "42", "imageHeight": "42", "rounded": "1",
    },
}

# Sizes (px, or a fraction of the height for documents) that draw.io uses if the style has none
_SIZES: Dict[str, Dict[str, float]] = {
    "swimlane": {"startSize": 23.0},
    "table": {"startSize": 40.0},
    "tablerow": {"startSize": 40.0},
    "umllifeline": {"size": 40.0},
    "umlframe": {"width": 60.0, "height": 30.0},
    "note": {"size": 30.0},
    "folder": {"tabWidth": 60.0, "tabHeight": 20.0},
    "cylinder3": {"size": 15.0},
    "document": {"size": 0.3},
}

# Slant of a parallelogram, as a fraction of its height
PARALLELOGRAM_SKEW: float = 0.2


def find_preset(shape_type: Optional[str]) -> Optional[str]:
    """Return the PowerPoint shape for a draw.io shape type, or None if there is none."""
    return _PRESETS.get((shape_type or "").lower())


def style_number(style: Mapping[str, str], key: str, default: float) -> float:
    """Return a number of a style, or the default if it is missing or broken."""
    try:
        return float(style.get(key))
    except (TypeError, ValueError):
        return default


def shape_size(shape_type: str, style: Mapping[str, str], key: str) -> float:
    """Return a size of a shape: the one in its style or the default of draw.io."""
    return style_number(style, key, _SIZES[shape_type][key])
