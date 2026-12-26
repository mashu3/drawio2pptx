"""
Turns the edges of draw.io into connectors of the intermediate model, and their labels into texts.
"""
import math
from dataclasses import replace
from typing import Dict, List, Mapping, Optional, Tuple, Union

from lxml import etree as ET

from ..geom.perimeter import Outline, Rect, anchor_point, perimeter_point
from ..geom.polyline import label_normal, point_along
from ..geom.routing import (
    End, elbow_bends, isometric_bends, loop_bends, message_bends, orthogonal_bends, relation_bends, segment_bends, tidy,
    waypoint_bends,
)
from ..model.intermediate import Arrow, ConnectorElement, GroupElement, Label, TextElement
from .geometry import get_parent_position
from .labels import get_margins
from .style import StyleExtractor
from .text import TextReader, estimate_text_size

Point = Tuple[float, float]
LabelElement = Union[TextElement, GroupElement]  # Cells of tables are a group

# Edge styles whose lines end at right angles to shapes
_ORTHOGONAL_STYLES = ("elbow", "orthogonal", "segment", "entityrelation", "sidetoside", "toptobottom")

# How far (px) a loose end may be from a shape and still be attached to it
_ATTACH_DISTANCE = 30.0

# Space (px) between a shape and a label that would overlap it
_LABEL_GAP = 5.0


def read_connector_points(cell: ET.Element, page: ET.Element) -> Tuple[List[Point], Optional[Point], Optional[Point]]:
    """Return the waypoints of an edge and the points where its loose ends are, in page coordinates."""
    geometry = cell.find(".//mxGeometry")
    if geometry is None:
        return [], None, None
    parent_x, parent_y = get_parent_position(cell.get("parent"), page)

    def position(point: ET.Element) -> Point:
        return (float(point.get("x") or 0) + parent_x, float(point.get("y") or 0) + parent_y)

    ends: Dict[str, Point] = {}
    loose: List[Point] = []
    for point in geometry.findall("./mxPoint"):
        role = (point.get("as") or "").strip()
        if role in ("sourcePoint", "targetPoint"):
            ends[role] = position(point)
        elif role != "offset":
            loose.append(position(point))
    array = geometry.find('./Array[@as="points"]')
    waypoints = loose if array is None else [position(point) for point in array.findall("./mxPoint")]
    return waypoints, ends.get("sourcePoint"), ends.get("targetPoint")


def _find_shape_at(point: Point, outlines: Mapping[str, Outline]) -> Optional[str]:
    """Return the id of the shape that a loose end touches, or None. The one with the nearest center wins."""
    distances = {}
    for shape_id, outline in outlines.items():
        if outline.line:
            continue
        area = outline.area.grow(_ATTACH_DISTANCE)
        if area.x <= point[0] <= area.right and area.y <= point[1] <= area.bottom:
            distances[shape_id] = math.dist(point, area.center)
    return min(distances, key=distances.get) if distances else None


def _get_lifeline(cell_id: Optional[str], page: ET.Element) -> Optional[str]:
    """The lifeline of a sequence diagram that a bar belongs to, or the shape itself."""
    cells = {cell.get("id"): cell for cell in page.iter("mxCell")}
    parent = cells[cell_id].get("parent") if cell_id in cells else None
    is_bar = parent in cells and "shape=umlLifeline" in cells[parent].get("style", "")
    return parent if is_bar and "shape=umlLifeline" not in cells[cell_id].get("style", "") else cell_id


def _get_jetty_size(values: Mapping[str, str], end: str, marker: str) -> float:
    """How far an orthogonal connector runs straight before its first bend."""
    size = values.get(f"{end}JettySize", values.get("jettySize", "10"))
    try:
        if size != "auto":
            return float(size)
        arrow = values.get(f"{marker}Arrow", "none" if marker == "start" else "classic")
        if arrow == "none":
            return 20.0
        return max(2, math.ceil((float(values.get(f"{marker}Size", 6)) + 10) / 10)) * 10.0
    except ValueError:
        return 10.0


def _move_label_off_shape(x: float, y: float, w: float, h: float, shape: Rect, push_to_right: bool) -> Point:
    """Move a label that overlaps a shape beside or below it."""
    right, bottom = x + w, y + h
    if (shape.x <= x <= shape.right and shape.y <= y <= shape.bottom) or (
        shape.x <= right <= shape.right and shape.y <= bottom <= shape.bottom
    ):
        return (shape.right + _LABEL_GAP if push_to_right else shape.x - w - _LABEL_GAP, y)
    if x <= shape.x <= right and y <= shape.y <= bottom:
        return (x, shape.bottom + _LABEL_GAP)
    return (x, y)


def _number(element: Optional[ET.Element], name: str) -> float:
    try:
        return float(element.get(name) or 0) if element is not None else 0.0
    except ValueError:
        return 0.0


def _get_label_end(cell: ET.Element, align: Optional[str]) -> Optional[str]:
    """Whether a label belongs to the "start" or the "end" of its connector, or None for the middle."""
    geometry = cell.find(".//mxGeometry")
    if geometry is None or geometry.get("relative") != "1":
        return None
    position = _number(geometry, "x")
    if align == "left" and position <= -0.5:
        return "start"
    return "end" if align == "right" and position >= 0.5 else None


def _get_label_anchor(cell: ET.Element, points: List[Point], orthogonal: bool, end: Optional[str]) -> Point:
    """The point of a connector that a label is placed at, including the offset of the label."""
    geometry = cell.find(".//mxGeometry")
    x, y = _number(geometry, "x"), _number(geometry, "y")
    offset = geometry.find('./mxPoint[@as="offset"]') if geometry is not None else None
    relative = geometry is not None and geometry.get("relative") == "1"
    fraction = {"start": 0.0, "end": 1.0}.get(end, 0.5)
    if relative and end is None:
        # -1 is the source, 0 the middle and 1 the target
        fraction += x / 2 if -1 <= x <= 1 else x
    (base_x, base_y), vector = point_along(points, fraction)
    normal_x, normal_y = label_normal(vector, orthogonal)
    base_x += normal_x * y + _number(offset, "x")
    base_y += normal_y * y + _number(offset, "y")
    return (base_x, base_y) if relative else (base_x + x, base_y + y)


def sort_connectors(cells: List[ET.Element]) -> List[ET.Element]:
    """Put connectors that end at another connector after it, because they depend on its path."""
    by_id = {cell.get("id"): cell for cell in cells if cell.get("id")}
    result, seen = [], set()
    for first in cells:
        stack = [] if first in seen else [first]
        while stack:
            cell = stack[-1]
            seen.add(cell)
            needed = [by_id[cell.get(end)] for end in ("source", "target") if cell.get(end) in by_id]
            needed = [other for other in needed if other not in seen]
            if needed:
                stack.append(needed[0])
            else:
                result.append(stack.pop())
    return result


class ConnectorReader:
    """Reads edges."""

    def __init__(self, style_extractor: StyleExtractor, text_reader: TextReader):
        self.style_extractor = style_extractor
        self.text_reader = text_reader

    def read(
        self, cell: ET.Element, page: ET.Element, outlines: Mapping[str, Outline]
    ) -> Tuple[Optional[ConnectorElement], List[LabelElement]]:
        """Return the connector of a cell and its labels."""
        style_str = cell.get("style", "")
        values = self.style_extractor.extract_style_values(style_str)
        source_id, target_id = cell.get("source"), cell.get("target")
        waypoints, source_point, target_point = read_connector_points(cell, page)
        source, target = outlines.get(source_id), outlines.get(target_id)
        if (source or source_point) and (target or target_point):
            is_self_call = "sequence" in values.get("edgeStyle", "").lower() and (
                _get_lifeline(source_id, page) == _get_lifeline(target_id, page)
            )
            points = self._resolve_points(
                source, target, waypoints, source_point, target_point, values, is_self_call
            )
        elif len(waypoints) >= 2:
            points = waypoints
        else:
            return None, []

        # An end that only touches a shape is attached to it, but the line stays where it was drawn.
        # A line with two loose ends stays loose.
        if source_id or target_id or not (source_point and target_point):
            if not target and target_point and not target_id:
                target_id = _find_shape_at(target_point, outlines)
            if not source and source_point and not source_id:
                source_id = _find_shape_at(source_point, outlines)

        edge_style = values.get("edgeStyle", "").lower()
        orthogonal = "orthogonal" in edge_style or "elbow" in edge_style
        style = self.style_extractor.build_style(cell, page, self.style_extractor.extract_fill_color(cell))
        bezier = values.get("bezier") == "1" and values.get("curved") == "1"
        radius = self.style_extractor.extract_style_float(style_str, "arcSize", 20.0) / 2
        connector = ConnectorElement(
            id=cell.get("id"),
            link=cell.get("link"),
            points=points,
            curved=values.get("curved") == "1" or (not orthogonal and "curved" in edge_style),
            bezier=bezier,
            corner_radius=radius if values.get("rounded", "1") == "1" else 0.0,
            source_id=source_id,
            target_id=target_id,
            start_arrow=self._read_arrow(values, "start", style.stroke),
            end_arrow=self._read_arrow(values, "end", style.stroke, "classic"),
            style=style,
        )
        return connector, self._read_labels(cell, page, connector, orthogonal, outlines)

    def _read_arrow(
        self, values: Mapping[str, str], end: str, line_color: Optional[str], default: Optional[str] = None
    ) -> Optional[Arrow]:
        name = values.get(f"{end}Arrow", default)
        if not name or name.lower() == "none":
            return None
        try:
            size = float(values[f"{end}Size"])
        except (KeyError, ValueError):
            size = None
        colors = [self.style_extractor.color_parser.parse(values.get(f"{end}{part}Color")) for part in ("Fill", "Stroke")]
        fill, stroke = (None if color == line_color else color for color in colors)
        return Arrow(name, filled=values.get(f"{end}Fill") != "0", size=size, fill=fill, stroke=stroke)

    @staticmethod
    def _resolve_points(
        source: Optional[Outline], target: Optional[Outline], waypoints: List[Point],
        source_point: Optional[Point], target_point: Optional[Point], values: Mapping[str, str],
        is_self_call: bool = False,
    ) -> List[Point]:
        """
        The path of a connector as draw.io draws it. An end without a shape stays at its point.

        First come the ends that are fixed, then the bends, and last the ends that are free to
        move along the outline of their shape, because these depend on the bends.
        """
        def number(key: str, default: Optional[float] = None) -> Optional[float]:
            try:
                return float(values[key])
            except (KeyError, ValueError):
                return default

        fixed: List[Optional[Point]] = []
        for shape, point, name in ((source, source_point, "exit"), (target, target_point, "entry")):
            rel_x, rel_y = number(f"{name}X"), number(f"{name}Y")
            if shape is None:
                fixed.append(point)
            elif rel_x is None or rel_y is None:
                fixed.append(None)
            else:
                fixed.append(anchor_point(
                    shape, rel_x, rel_y, number(f"{name}Dx", 0.0), number(f"{name}Dy", 0.0),
                    on_outline=values.get(f"{name}Perimeter") != "0",
                ))
        ends = [
            End(shape.area, point, values.get(f"{name}PortConstraint") or shape.style.get("portConstraint", ""))
            if shape is not None else End(None, point)
            for shape, point, name in zip((source, target), fixed, ("source", "target"))
        ]

        edge_style = values.get("edgeStyle", "").lower()
        orthogonal = any(name in edge_style for name in _ORTHOGONAL_STYLES)
        # Connectors with orthogonalLoop=1 and a fixed end take the usual way
        is_loop = source is not None and source is target and len(waypoints) < 2 and (
            fixed == [None, None] or values.get("orthogonalLoop") != "1"
        )
        if is_loop and None not in fixed:
            bends = list(waypoints)
        elif is_loop or source is not None and "loop" in edge_style:
            bends = loop_bends(
                source.area, waypoints[0] if waypoints else None, values.get("direction", "west"), number("segment", 10.0)
            )
        elif "elbow" in edge_style:
            bends = elbow_bends(*ends, waypoints[0] if waypoints else None, values.get("elbow") == "vertical")
        elif "sequence" in edge_style:
            right = None
            if is_self_call and source is not None and target is not None:
                area = source.area
                right = perimeter_point(source, (area.right + 1, (fixed[0] or area.center)[1]))[0]
            bends = message_bends(*ends, waypoints, right)
            orthogonal = bool(bends)
        elif "sidetoside" in edge_style or "toptobottom" in edge_style:
            bends = elbow_bends(
                *ends, waypoints[0] if waypoints else None, vertical="toptobottom" in edge_style, forced=True
            )
        elif "isometric" in edge_style:
            bends = isometric_bends(*ends, waypoints[0] if waypoints else None, values.get("elbow") == "vertical")
        elif orthogonal and waypoints:
            bends = waypoint_bends(*ends, waypoints)
        elif "entityrelation" in edge_style:
            bends = relation_bends(*ends, stub=number("segment", 30.0))
        elif "segment" in edge_style:
            bends = segment_bends(*ends)
        elif orthogonal:
            bends = orthogonal_bends(*ends, buffers=(
                _get_jetty_size(values, "source", "start"), _get_jetty_size(values, "target", "end"),
            ))
        else:
            bends = list(waypoints)

        path: List[Optional[Point]] = [fixed[0], *bends, fixed[1]]
        for index, neighbor, shape, other, name in (
            (-1, -2, target, ends[0], "target"), (0, 1, source, ends[1], "source"),
        ):
            if path[index] is None:
                spacing = number("perimeterSpacing", 0.0) + number(f"{name}PerimeterSpacing", 0.0)
                towards = path[neighbor] or other.area.center
                path[index] = perimeter_point(shape, towards, orthogonal, spacing)
        return tidy(path)

    def _read_labels(
        self, cell: ET.Element, page: ET.Element, connector: ConnectorElement, orthogonal: bool,
        outlines: Mapping[str, Outline],
    ) -> List[LabelElement]:
        """The label of the edge itself, and those that are cells of their own."""
        color = self.style_extractor.extract_font_color(cell)
        background = self.style_extractor.extract_label_background_color(cell)
        style_str = cell.get("style", "")
        align = self.style_extractor.extract_style_value(style_str, "align")
        anchor = _get_label_anchor(cell, connector.points, orthogonal, _get_label_end(cell, align))
        labels = [self._build_label(cell, color, background, *anchor)]
        if connector.id:
            for child in page.iter("mxCell"):
                if child.get("parent") != connector.id or child.get("vertex") != "1":
                    continue
                if "edgeLabel" in child.get("style", "") or child.get("connectable") == "0":
                    labels.append(self._read_label_cell(child, connector, orthogonal, color, outlines))
        return [label for label in labels if label is not None]

    def _read_label_cell(
        self, cell: ET.Element, connector: ConnectorElement, orthogonal: bool,
        color: Optional[str], outlines: Mapping[str, Outline],
    ) -> Optional[LabelElement]:
        """A label that is a cell of its own."""
        values = self.style_extractor.extract_style_values(cell.get("style", ""))
        end = _get_label_end(cell, values.get("align"))
        x, y = _get_label_anchor(cell, connector.points, orthogonal, end)
        text = self._build_label(
            cell, self.style_extractor.extract_font_color(cell) or color,
            self.style_extractor.extract_label_background_color(cell), x, y,
        )
        if text is None or isinstance(text, GroupElement):
            return text
        w, h = text.label.w, text.label.h
        text.x = {"start": x, "end": x - w}.get(end, text.x)
        if values.get("verticalAlign") in ("top", "bottom"):
            text.y = y - h  # above the line
        shape = outlines.get({"start": connector.source_id, "end": connector.target_id}.get(end))
        if shape and not shape.line:
            text.x, text.y = _move_label_off_shape(text.x, text.y, w, h, shape.area, push_to_right=end == "start")
        return text

    def _build_label(
        self, cell: ET.Element, color: Optional[str], background: Optional[str], x: float, y: float
    ) -> Optional[LabelElement]:
        """The text of a cell, centered on a point."""
        value, style_str = cell.get("value", ""), cell.get("style", "")
        paragraphs = self.text_reader.extract_text(value, color, style_str) if value.strip() else []
        if not paragraphs:
            return None
        w, h = estimate_text_size(paragraphs)
        values = self.style_extractor.extract_style_values(style_str)
        vertical_align = values.get("verticalAlign", "").lower()
        label = Label(
            paragraphs, w=w, h=h, word_wrap=False, background=background, inside=False,
            insets=tuple(
                self.style_extractor.extract_style_float(style_str, f"spacing{side}", 0.0)
                for side in ("Top", "Left", "Bottom", "Right")
            ),
            vertical_align=vertical_align if vertical_align in ("top", "bottom") else "middle",
        )
        self.text_reader.format_label(label, cell)
        align = values.get("align", "").lower()
        texts = self.text_reader.place_html(replace(
            label, w=0.0, h=0.0, insets=get_margins(values, align, label.vertical_align),
            vertical=values.get("horizontal") == "0",
        ), cell, color)
        if texts:
            elements = [TextElement(x=x, y=y, label=text) for text in texts]
            return elements[0] if len(elements) == 1 else GroupElement(elements=elements)
        return TextElement(x=x - w / 2, y=y - h / 2, label=label)
