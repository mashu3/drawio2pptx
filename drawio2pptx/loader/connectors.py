"""
Turns the edges of draw.io into connectors of the intermediate model, and their labels into texts.
"""
import math
from typing import Dict, List, Mapping, Optional, Tuple, Union

from lxml import etree as ET

from ..data.lines import DEFAULT_ARROW_SIZE, FILL_PATTERNS, find_native_arrow
from ..data.shapes import style_number
from ..geom.perimeter import Outline, Rect, anchor_point, perimeter_point, turned_bounds
from ..geom.polyline import flatten_path, label_point, slope_at
from ..geom.routing import (
    End, elbow_bends, isometric_bends, loop_bends, message_bends, orthogonal_bends, relation_bends, segment_bends, tidy,
    waypoint_bends,
)
from ..model.intermediate import Arrow, ConnectorElement, GroupElement, Label, TextElement
from ..numbers import parse_number
from .geometry import PageCells, get_parent_position
from .labels import estimate_size, get_label_side, get_margins, pad_label, shrink_to_text
from .style import StyleExtractor, is_rough
from .text import TextReader

Point = Tuple[float, float]
LabelElement = Union[TextElement, GroupElement]  # Cells of tables are a group

# Edge styles whose lines end at right angles to shapes
_ORTHOGONAL_STYLES = ("elbow", "orthogonal", "segment", "entityrelation", "sidetoside", "toptobottom")

# How far (px) a loose end may be from a shape and still be attached to it
_ATTACH_DISTANCE = 30.0

# Size of the smallest arrowheads that show their hatching, in line widths, and those that have other fills or none
_HATCHED_SIZE = 12.0
_NEVER_HATCHED = ("er", "many", "open", "sysml")


def read_connector_points(cell: ET.Element, cells: PageCells) -> Tuple[List[Point], Optional[Point], Optional[Point]]:
    """Return the waypoints of an edge and the points where its loose ends are, in page coordinates."""
    geometry = cell.find(".//mxGeometry")
    if geometry is None:
        return [], None, None
    parent_x, parent_y = get_parent_position(cell.get("parent"), cells)

    def position(point: ET.Element) -> Point:
        return (_number(point, "x") + parent_x, _number(point, "y") + parent_y)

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


def _is_not_drawn(cell_id: Optional[str], cells: PageCells) -> bool:
    """Whether the end of a connector is a layer, or another connector that has no end itself."""
    cell = cells.find(cell_id)
    return cell is not None and cell.get("vertex") != "1"


def _get_lifeline(cell_id: Optional[str], cells: PageCells) -> Optional[str]:
    """The lifeline of a sequence diagram that a bar belongs to, or the shape itself."""
    def is_lifeline(cell: Optional[ET.Element]) -> bool:
        return cell is not None and "shape=umlLifeline" in cell.get("style", "")

    cell = cells.find(cell_id)
    parent_id = cell.get("parent") if cell is not None else None
    return parent_id if is_lifeline(cells.find(parent_id)) and not is_lifeline(cell) else cell_id


def _get_jetty_size(values: Mapping[str, str], end: str, marker: str) -> float:
    """How far an orthogonal connector runs straight before its first bend."""
    size = values.get(f"{end}JettySize", values.get("jettySize", "10"))
    if size == "auto":
        if values.get(f"{marker}Arrow", "none" if marker == "start" else "classic") == "none":
            return 20.0
        arrow_size = parse_number(values.get(f"{marker}Size", "6"))
        return 10.0 if arrow_size is None else max(2, math.ceil((arrow_size + 10) / 10)) * 10.0
    result = parse_number(size)
    return 10.0 if result is None else result


def _number(element: Optional[ET.Element], name: str) -> float:
    return parse_number(element.get(name)) or 0.0 if element is not None else 0.0


def is_label(cell: ET.Element) -> bool:
    """Whether a cell in a connector is a label. Other cells with a size are shapes."""
    geometry = cell.find(".//mxGeometry")
    has_size = _number(geometry, "width") > 0 and _number(geometry, "height") > 0
    return not has_size or "edgeLabel" in cell.get("style", "") or cell.get("connectable") == "0"


def _get_label_area(cell: ET.Element, points: List[Point], origin: Point) -> Rect:
    """
    Where the label of a connector goes, which is just a point unless it is a cell with a size of its own.

    Args:
        origin: Position of the parent of the connector
    """
    geometry = cell.find(".//mxGeometry")
    offset = geometry.find('./mxPoint[@as="offset"]') if geometry is not None else None
    x, y = _number(geometry, "x"), _number(geometry, "y")
    is_label_cell = cell.get("vertex") == "1"
    if geometry is None or geometry.get("relative") == "1":
        x, y = label_point(points, x, y)
    elif is_label_cell:
        x, y = x + origin[0], y + origin[1]
    else:
        # draw.io ignores the position then
        x, y = ((min(values) + max(values)) / 2 for values in zip(*points))
    w, h = (_number(geometry, "width"), _number(geometry, "height")) if is_label_cell else (0.0, 0.0)
    return Rect(x + _number(offset, "x"), y + _number(offset, "y"), max(w, 0.0), max(h, 0.0))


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
        self, cell: ET.Element, cells: PageCells, outlines: Mapping[str, Outline]
    ) -> Tuple[Optional[ConnectorElement], List[LabelElement]]:
        """Return the connector of a cell and its labels."""
        style_str = cell.get("style", "")
        values = self.style_extractor.extract_style_values(style_str)
        source_id, target_id = cell.get("source"), cell.get("target")
        waypoints, source_point, target_point = read_connector_points(cell, cells)
        source, target = outlines.get(source_id), outlines.get(target_id)
        # draw.io does not draw a line without an end, even if it has bends
        if not (source or source_point and not _is_not_drawn(source_id, cells)):
            return None, []
        if not (target or target_point and not _is_not_drawn(target_id, cells)):
            return None, []
        is_self_call = "sequence" in values.get("edgeStyle", "").lower() and (
            _get_lifeline(source_id, cells) == _get_lifeline(target_id, cells)
        )
        points = self._resolve_points(source, target, waypoints, source_point, target_point, values, is_self_call)

        # An end that only touches a shape is attached to it, but the line stays where it was drawn.
        # A line with two loose ends stays loose.
        if source_id or target_id or not (source_point and target_point):
            if not target and target_point and not target_id:
                target_id = _find_shape_at(target_point, outlines)
            if not source and source_point and not source_id:
                source_id = _find_shape_at(source_point, outlines)

        edge_style = values.get("edgeStyle", "").lower()
        orthogonal = "orthogonal" in edge_style or "elbow" in edge_style
        style = self.style_extractor.build_style(cell, cells.page)
        # draw.io ignores it for these two
        bezier = values.get("bezier") == "1" and values.get("shape", "").lower() not in ("flexarrow", "link")
        radius = self.style_extractor.extract_style_float(style_str, "arcSize", 20.0) / 2
        connector = ConnectorElement(
            id=cell.get("id"),
            link=cell.get("link"),
            points=points,
            curved=bezier or values.get("curved") == "1" or (not orthogonal and "curved" in edge_style),
            bezier=bezier,
            corner_radius=radius if values.get("rounded", "1") == "1" else 0.0,
            source_id=source_id,
            target_id=target_id,
            start_arrow=self._read_arrow(values, "start", style.stroke),
            end_arrow=self._read_arrow(values, "end", style.stroke, "classic"),
            style=style,
        )
        opacity = self.style_extractor.extract_opacity(style_str)
        if opacity["fill"] != opacity["stroke"]:
            color_alpha = style.stroke_opacity / opacity["stroke"] if opacity["stroke"] else 1.0
            for arrow in filter(None, (connector.start_arrow, connector.end_arrow)):
                arrow.fill_opacity = opacity["fill"] * color_alpha
        self._hatch_arrows(connector, values)
        return connector, self._read_labels(cell, cells, connector)

    def _read_arrow(
        self, values: Mapping[str, str], end: str, line_color: Optional[str], default: Optional[str] = None
    ) -> Optional[Arrow]:
        name = values.get(f"{end}Arrow", default)
        if not name or name.lower() == "none":
            return None
        size = parse_number(values.get(f"{end}Size"))
        colors = [self.style_extractor.color_parser.parse(values.get(f"{end}{part}Color")) for part in ("Fill", "Stroke")]
        fill, stroke = (None if color == line_color else color for color in colors)
        return Arrow(name, filled=values.get(f"{end}Fill") != "0", size=size, fill=fill, stroke=stroke)

    @staticmethod
    def _hatch_arrows(connector: ConnectorElement, values: Mapping[str, str]) -> None:
        """
        Give arrowheads the hatching of draw.io, or make them hollow if they are too small for it.

        Those that follow a shape together with their line stay as they are, because PowerPoint has no hatched ones.
        """
        name = values.get("fillStyle") or "auto"
        sketched = is_rough(values)
        if name == "solid" or not sketched and (name == "hachure" or name not in FILL_PATTERNS):
            return
        width = connector.style.stroke_width
        for arrow in (connector.start_arrow, connector.end_arrow):
            if arrow is None or not arrow.filled or arrow.type.lower().startswith(_NEVER_HATCHED):
                continue
            if (connector.source_id or connector.target_id) and find_native_arrow(arrow, width):
                continue
            size = DEFAULT_ARROW_SIZE if arrow.size is None else arrow.size
            if size < _HATCHED_SIZE * max(width, 1.0):
                arrow.filled = False
            else:
                arrow.pattern = "cross-hatch" if name == "cross-hatch" else "hachure"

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
            value = parse_number(values.get(key))
            return default if value is None else value

        fixed: List[Optional[Point]] = []
        for shape, point, name in ((source, source_point, "exit"), (target, target_point, "entry")):
            rel_x, rel_y = number(f"{name}X"), number(f"{name}Y")
            if shape is None:
                fixed.append(point)
            elif shape.style.get("perimeter") == "centerPerimeter":
                fixed.append(shape.area.center)
            elif rel_x is None or rel_y is None:
                fixed.append(None)
            else:
                fixed.append(anchor_point(
                    shape, rel_x, rel_y, number(f"{name}Dx", 0.0), number(f"{name}Dy", 0.0),
                    on_outline=values.get(f"{name}Perimeter") != "0",
                ))
        ends = [
            End(shape.area, point, shape.style.get("portConstraint") or values.get(f"{name}PortConstraint", ""))
            if shape is not None else End(None, point)
            for shape, point, name in zip((source, target), fixed, ("source", "target"))
        ]

        edge_style = values.get("edgeStyle", "").lower() if values.get("noEdgeStyle", "0") == "0" else ""
        orthogonal = any(name in edge_style for name in _ORTHOGONAL_STYLES)
        # Connectors with orthogonalLoop=1 and a fixed end take the usual way
        is_loop = source is not None and source is target and len(waypoints) < 2 and (
            fixed == [None, None] or values.get("orthogonalLoop") != "1"
        )
        if is_loop or "loop" in edge_style:
            if None not in fixed:
                bends = list(waypoints)
            elif source is None:
                bends = []
            else:
                bends = loop_bends(
                    source.area, waypoints[0] if waypoints else None, values.get("direction", "west"),
                    number("segment", 10.0),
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
        elif "entityrelation" in edge_style:
            bends = relation_bends(*ends, stub=number("segment", 30.0))
        elif orthogonal and waypoints:
            bends = waypoint_bends(*ends, waypoints)
        elif "segment" in edge_style:
            bends = segment_bends(*ends)
        elif orthogonal:
            buffers = (_get_jetty_size(values, "source", "start"), _get_jetty_size(values, "target", "end"))
            if source is target:
                buffers = (max(buffers),) * 2
            turned = (
                end._replace(bounds=turned_bounds(shape)) if shape is not None else end
                for end, shape in zip(ends, (source, target))
            )
            bends = orthogonal_bends(*turned, buffers=buffers)
        else:
            bends = list(waypoints)
        if "orthogonal" in values and "isometric" not in edge_style:
            orthogonal = values["orthogonal"] != "0"

        path: List[Optional[Point]] = [fixed[0], *bends, fixed[1]]
        for index, neighbor, shape, other, name in (
            (-1, -2, target, ends[0], "target"), (0, 1, source, ends[1], "source"),
        ):
            if path[index] is None:
                spacing = number("perimeterSpacing", 0.0) + number(f"{name}PerimeterSpacing", 0.0)
                towards = path[neighbor] or other.area.center
                path[index] = perimeter_point(shape, towards, orthogonal, spacing)
        return tidy(path)

    def _read_labels(self, cell: ET.Element, cells: PageCells, connector: ConnectorElement) -> List[LabelElement]:
        """The label of the edge itself, and those that are cells of their own."""
        color = self.style_extractor.extract_font_color(cell)
        origin = get_parent_position(cell.get("parent"), cells)
        items = [cell]
        if connector.id:
            items += [
                child for child in cells.find_children(connector.id) if child.get("vertex") == "1" and is_label(child)
            ]
        labels = [self._build_label(item, color, connector, origin) for item in items]
        return [label for label in labels if label is not None]

    def _build_label(
        self, cell: ET.Element, default_color: Optional[str], connector: ConnectorElement, origin: Point,
    ) -> Optional[LabelElement]:
        """The text of a cell. Without a size, the area is a point that the text is next to or around."""
        extractor, area = self.style_extractor, _get_label_area(cell, connector.points, origin)
        value, style_str = cell.get("value", ""), cell.get("style", "")
        color = extractor.extract_font_color(cell) or default_color
        paragraphs = self.text_reader.extract_text(value, color, style_str) if value.strip() else []
        if not paragraphs:
            return None
        values = extractor.extract_style_values(style_str)
        align, vertical_align = values.get("align", "").lower(), values.get("verticalAlign", "").lower()
        side_x, side_y = get_label_side(values, False)
        label = Label(
            paragraphs, side_x * area.w, side_y * area.h, area.w, area.h, inside=False,
            word_wrap=area.w > 0 and extractor.extract_word_wrap(style_str),
            background=extractor.extract_label_background_color(cell), vertical=values.get("horizontal") == "0",
            vertical_align=vertical_align if vertical_align in ("top", "bottom") else "middle",
        )
        label.insets = get_margins(values, align, label.vertical_align)
        self.text_reader.format_label(label, cell)
        texts = self.text_reader.place_html(label, cell, color)
        if not texts:
            label.vertical = False
            texts = [pad_label(shrink_to_text(label, align, estimate_size(label.paragraphs)), values)]
        # Labels turn around the center of their area. Only those that are cells of their own can be turned.
        rotation = style_number(values, "rotation", 0.0) if cell.get("vertex") == "1" else 0.0
        if values.get("labelAutoRotate") == "1":
            path = flatten_path(connector.points, connector.curved, connector.bezier, 0.0)
            rotation = slope_at(path, (area.x + area.w / 2, area.y + area.h / 2))
        if rotation:
            for text in texts:
                text.x, text.y = text.x - area.w / 2, text.y - area.h / 2
            area = Rect(area.x + area.w / 2, area.y + area.h / 2, 0.0, 0.0)
        elements = [TextElement(x=area.x, y=area.y, label=text, rotation=rotation) for text in texts]
        return elements[0] if len(elements) == 1 else GroupElement(elements=elements)
