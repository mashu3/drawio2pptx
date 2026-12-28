"""
Turns the tables of draw.io into tables of PowerPoint.

draw.io draws a table as a box with rows and cells inside. Where a table of PowerPoint cannot do the same,
such as with connectors to single rows, it stays a group of shapes, and only gets the lines between its cells.
Cells that cannot be cells of PowerPoint, such as icons, stay shapes in front of an empty cell.
"""
import math
from dataclasses import dataclass, field, replace
from typing import Dict, List, Mapping, Optional, Set, Tuple

from lxml import etree as ET

from ..data.shapes import shape_size
from ..geom.perimeter import Outline
from ..model.intermediate import (
    SHAPE_FILL, SHAPE_STROKE, ConnectorElement, Element, ShapeElement, Style, TableCell, TableElement, Transform,
    VectorPart,
)
from .color import ColorParser
from .frames import corner_box
from .labels import fit_table_cell

Item = Tuple[ET._Element, List[Element]]

_TOLERANCE = 0.5  # Edges that are closer (px) are the same
_SIDES = ("top", "left", "bottom", "right")


@dataclass
class _Row:
    shape: ShapeElement
    style: Mapping[str, str]
    title: Optional["_Area"] = None  # Has the fill of the row, whose cells then have another one
    fill: Style = field(default_factory=Style)  # Behind the cells

    @property
    def is_filled(self) -> bool:
        """Whether it hides the lines of the table behind its cells."""
        return self.fill.fill is not None and self.fill.fill_opacity >= 1


@dataclass
class _Area:
    """The title of a table or row, or a cell. The position is relative to the table."""
    kind: str  # title, row-title or cell
    x: float
    y: float
    w: float
    h: float
    shape: ShapeElement
    style: Mapping[str, str]
    row: int = -1
    has_grid_lines: bool = False  # Draws the lines between it and the others itself if it has a fill


@dataclass
class _Table:
    shape: ShapeElement
    style: Mapping[str, str]
    rows: List[_Row] = field(default_factory=list)
    areas: List[_Area] = field(default_factory=list)


@dataclass
class _Grid:
    """The areas in columns and rows. The lines are above and left of each slot, and at the end."""
    xs: List[float]
    ys: List[float]
    slots: List[List[Optional[int]]]  # Index of the area, by row and column
    across: List[List[Optional[Style]]]  # Horizontal lines, by row and column
    down: List[List[Optional[Style]]]  # Vertical lines, by row and column


def _line(style: Style) -> Optional[Style]:
    """The line of a style without its fill."""
    if style.stroke is None or style.stroke_width <= 0:
        return None
    return Style(
        stroke=style.stroke, stroke_width=style.stroke_width, stroke_opacity=style.stroke_opacity,
        dash=style.dash, dash_pattern=style.dash_pattern, line_cap=style.line_cap,
    )


def _is_opaque(shape: ShapeElement) -> bool:
    return shape.style.fill is not None and shape.style.fill_opacity >= 1


def _title_area(kind: str, shape: ShapeElement, style: Mapping[str, str], size: float, x: float, y: float) -> _Area:
    if style.get("horizontal", "1") == "0":
        return _Area(kind, x, y, min(size, shape.w), shape.h, shape, style)
    return _Area(kind, x, y, shape.w, min(size, shape.h), shape, style)


def _read(shape: ShapeElement, outline: Outline, children: Dict[str, List[Tuple[ShapeElement, Outline]]]) -> _Table:
    table = _Table(shape, outline.style)
    size = shape_size("table", outline.style, "startSize")
    if size > 0:
        table.areas.append(_title_area("title", shape, outline.style, size, 0.0, 0.0))
    for index, (row, row_outline) in enumerate(children.get(shape.id, [])):
        size = shape_size("tablerow", row_outline.style, "startSize") if row_outline.shape_type == "tablerow" else 0.0
        areas = []
        fill = _fill(row.style)
        if size > 0:
            areas.append(_title_area("row-title", row, row_outline.style, size, row.x - shape.x, row.y - shape.y))
            color = ColorParser().parse(row_outline.style.get("swimlaneFillColor"))
            fill = Style(fill=color, fill_opacity=row.style.fill_opacity)
        table.rows.append(_Row(row, row_outline.style, replace(areas[0], row=index) if areas else None, fill))
        for cell, cell_outline in children.get(row.id, []):
            areas.append(_Area(
                "cell", cell.x - shape.x, cell.y - shape.y, cell.w, cell.h, cell, cell_outline.style,
                has_grid_lines=cell_outline.shape_type == "partialrectangle",
            ))
        table.areas += [replace(area, row=index) for area in areas]
    return table


def _join_close(values: List[float]) -> List[float]:
    result: List[float] = []
    for value in sorted(values):
        if not result or value - result[-1] > _TOLERANCE:
            result.append(value)
    return result


def _find(values: List[float], value: float) -> int:
    return min(range(len(values)), key=lambda index: abs(values[index] - value))


def _make_grid(table: _Table) -> Optional[_Grid]:
    """Return the grid of a table with its lines, or None if areas overlap or stick out."""
    w, h = table.shape.w, table.shape.h
    areas = table.areas
    xs = _join_close([0.0, w, *(area.x for area in areas), *(area.x + area.w for area in areas)])
    ys = _join_close([0.0, h, *(area.y for area in areas), *(area.y + area.h for area in areas)])
    if min(xs[0], ys[0]) < -_TOLERANCE or xs[-1] > w + _TOLERANCE or ys[-1] > h + _TOLERANCE:
        return None
    rows, columns = len(ys) - 1, len(xs) - 1
    slots: List[List[Optional[int]]] = [[None] * columns for _ in range(rows)]
    for index, area in enumerate(areas):
        for row in range(_find(ys, area.y), _find(ys, area.y + area.h)):
            for column in range(_find(xs, area.x), _find(xs, area.x + area.w)):
                if slots[row][column] is not None:
                    return None
                slots[row][column] = index
    grid = _Grid(
        xs, ys, slots, [[None] * columns for _ in range(rows + 1)], [[None] * (columns + 1) for _ in range(rows)]
    )
    _add_table_lines(table, grid)
    return grid


def _add_table_lines(table: _Table, grid: _Grid) -> None:
    """Add the lines that belong to the table itself, and those next to the titles."""
    line = _line(table.shape.style)
    rows, columns = len(grid.slots), len(grid.slots[0])

    def between(first: Optional[int], second: Optional[int], key: str) -> Optional[Style]:
        if first == second:
            return None
        areas = [table.areas[index] for index in (first, second) if index is not None]
        kinds = {area.kind for area in areas}
        if "title" in kinds:
            return None if table.style.get("swimlaneLine") == "0" else line
        if key == "columnLines" and "row-title" in kinds:
            title = next(area for area in areas if area.kind == "row-title")
            return None if title.style.get("swimlaneLine") == "0" else _line(title.shape.style)
        if len(areas) == 2 and all(
            _is_opaque(area.shape) or area.kind == "cell" and table.rows[area.row].is_filled for area in areas
        ):
            return None  # Hidden behind the fill
        return None if table.style.get(key) == "0" else line

    for row in range(rows + 1):
        for column in range(columns):
            grid.across[row][column] = line if row in (0, rows) else between(
                grid.slots[row - 1][column], grid.slots[row][column], "rowLines"
            )
    for row in range(rows):
        for column in range(columns + 1):
            grid.down[row][column] = line if column in (0, columns) else between(
                grid.slots[row][column - 1], grid.slots[row][column], "columnLines"
            )


def _find_grid_lines(
    table: _Table, area: _Area, is_row: bool,
) -> List[Tuple[Style, float, float, float, float]]:
    """
    The lines that a row or cell with a fill draws between it and the others, in its own color. They hide the ones
    of the table. Each is a style with the start and end. The area of a row is only its title if it has one.
    """
    style = area.shape.style
    line = _line(style)
    has_fill = style.fill is not None or is_row and table.rows[area.row].fill.fill is not None
    if line is None or not has_fill:
        return []
    line = replace(line, dash=None, dash_pattern=[])
    x0, y0, x1, y1 = area.x, area.y, area.x + area.w, area.y + area.h
    result = []
    if table.style.get("rowLines") != "0":
        if area.row > 0:
            result.append((line, x0, y0, x1, y0))
        if area.row < len(table.rows) - 1:
            result.append((line, x0, y1, x1, y1))
    if not is_row and table.style.get("columnLines") != "0":
        cells = [other for other in table.areas if other.kind == "cell" and other.row == area.row]
        if area is not cells[0]:
            result.append((line, x0, y0, x0, y1))
        if area is not cells[-1]:
            result.append((line, x1, y0, x1, y1))
    return result


def _grid_lines_of_row(table: _Table, index: int) -> List[Tuple[Style, float, float, float, float]]:
    row = table.rows[index]
    shape = row.shape
    x, y = shape.x - table.shape.x, shape.y - table.shape.y
    return _find_grid_lines(table, row.title or _Area("cell", x, y, shape.w, shape.h, shape, row.style, index), True)


def _add_own_lines(table: _Table, grid: _Grid, boxes: Set[Optional[str]]) -> None:
    """Add the lines that rows and boxes in cells have themselves. They are in front of the ones of the table."""
    def surround(x: float, y: float, shape: ShapeElement, style: Mapping[str, str]) -> None:
        line = _line(shape.style)
        if line is None:
            return
        left, right = _find(grid.xs, x), _find(grid.xs, x + shape.w)
        top, bottom = _find(grid.ys, y), _find(grid.ys, y + shape.h)
        for side, row in (("top", top), ("bottom", bottom)):
            if style.get(side) != "0":
                grid.across[row][left:right] = [line] * (right - left)
        for side, column in (("left", left), ("right", right)):
            if style.get(side) != "0":
                for row in range(top, bottom):
                    grid.down[row][column] = line

    def draw(lines: List[Tuple[Style, float, float, float, float]]) -> None:
        for line, x0, y0, x1, y1 in lines:
            left, right, top, bottom = _find(grid.xs, x0), _find(grid.xs, x1), _find(grid.ys, y0), _find(grid.ys, y1)
            is_clear = line.stroke_opacity < 1  # The one behind it stays visible
            for column in range(left, right):
                grid.across[top][column] = is_clear and grid.across[top][column] or line
            for row in range(top, bottom):
                grid.down[row][left] = is_clear and grid.down[row][left] or line

    for index, row in enumerate(table.rows):
        surround(row.shape.x - table.shape.x, row.shape.y - table.shape.y, row.shape, row.style)
        draw(_grid_lines_of_row(table, index))
        for area in table.areas:
            if area.kind == "cell" and area.row == index and area.shape.id in boxes:
                surround(area.x, area.y, area.shape, area.style)
                if area.has_grid_lines:
                    draw(_find_grid_lines(table, area, False))


def _is_box(shape: ShapeElement, outline: Outline, shape_types: Tuple[str, ...]) -> bool:
    """Whether a shape without its text is a box that a cell of a table can look like."""
    return (
        outline.shape_type in shape_types and outline.style.get("glass") != "1" and shape.preset == "rect"
        and shape.transform == Transform() and shape.picture is None
        and (not shape.parts or outline.shape_type in ("tablerow", "partialrectangle"))  # Those are only its lines
    )


def _has_plain_fill(shape: ShapeElement) -> bool:
    return _is_plain(shape.style)


def _has_plain_text(shape: ShapeElement) -> bool:
    """Whether a cell of a table can have the text of a shape."""
    label = shape.label
    return shape.link is None and not shape.texts and (label is None or label.inside and label.border is None)


def _fill(style: Style) -> Style:
    """The fill of a style without its line."""
    return Style(
        fill=style.fill, gradient_color=style.gradient_color, gradient_direction=style.gradient_direction,
        fill_pattern=style.fill_pattern, fill_opacity=style.fill_opacity,
    )


def _is_plain(style: Style) -> bool:
    return style.gradient_color is None and style.fill_pattern is None


def _mix(front: Style, back: Style) -> Style:
    """The fill that looks like one in front of another. Both have a single color."""
    share = back.fill_opacity * (1 - front.fill_opacity)
    opacity = front.fill_opacity + share
    if opacity <= 0:
        return front
    channels = (
        (int(front.fill[i:i + 2], 16) * front.fill_opacity + int(back.fill[i:i + 2], 16) * share) / opacity
        for i in (0, 2, 4)
    )
    return Style(fill="".join(f"{math.floor(channel + 0.5):02X}" for channel in channels), fill_opacity=opacity)


def _find_fill(table: _Table, area: _Area, boxes: Set[Optional[str]]) -> Style:
    """What is behind the text of an area. A cell of PowerPoint has one fill, so it gets the mix of all."""
    if area.kind == "title":
        return _fill(table.shape.style)
    front, *others = _find_fills(table, area, boxes)
    for back in others:
        if front.fill_opacity >= 1 or not _is_plain(front) or not _is_plain(back):
            break
        front = _mix(front, back)
    return front


def _find_fills(table: _Table, area: _Area, boxes: Set[Optional[str]]) -> List[Style]:
    """The fills behind the text of an area, from the front."""
    shape = table.shape
    owners = [_fill(area.shape.style)] if area.kind == "row-title" or area.shape.id in boxes else []
    if area.kind == "cell":
        owners.append(table.rows[area.row].fill)
    fills = [fill for fill in owners if fill.fill]
    stripes = [_stripe_color(table, "Row", area.row)]
    if area.kind == "cell":
        columns = [other.x for other in table.areas if other.kind == "cell" and other.row == 0]
        column = max(sum(x <= area.x + _TOLERANCE for x in columns) - 1, 0)
        stripes.append(_stripe_color(table, "Column", column))
    fills += [Style(fill=color, fill_opacity=shape.style.fill_opacity) for color in stripes if color]
    fill = shape.header.body_fill if shape.header else shape.style.fill
    if fill or not fills:
        fills.append(Style(fill=fill, fill_opacity=shape.style.fill_opacity))
    return fills


def _stripe_color(table: _Table, name: str, index: int) -> Optional[str]:
    """The color of all rows or columns with an even or odd number. The first one is odd."""
    return ColorParser().parse(table.style.get(f"{'even' if index % 2 else 'odd'}{name}Color"))


def _make_stripes(table: _Table) -> List[ShapeElement]:
    """The colors of rows and columns, for tables that stay shapes."""
    shape = table.shape
    left = top = 0.0
    if table.areas and table.areas[0].kind == "title":
        title = table.areas[0]
        left, top = (title.w, 0.0) if table.style.get("horizontal", "1") == "0" else (0.0, title.h)
    boxes = [
        (_stripe_color(table, "Column", index), area.x, top, area.w, shape.h - top)
        for index, area in enumerate(area for area in table.areas if area.kind == "cell" and area.row == 0)
    ]
    boxes += [
        (_stripe_color(table, "Row", index), left, row.shape.y - shape.y, shape.w - left, row.shape.h)
        for index, row in enumerate(table.rows)
    ]
    r = shape.adjustments[0] * min(shape.w, shape.h) if shape.preset == "roundRect" else 0.0
    parts = [
        VectorPart(corner_box(x, y, w, h, shape.w, shape.h, r), color)
        for color, x, y, w, h in boxes if color and w > 0 and h > 0
    ]
    if not parts:
        return []
    return [ShapeElement(
        id=f"{shape.id}-stripes", x=shape.x, y=shape.y, w=shape.w, h=shape.h, parts=parts,
        style=Style(fill_opacity=shape.style.fill_opacity),
    )]


def _build(
    table: _Table, grid: _Grid, boxes: Set[Optional[str]], plain: Set[Optional[str]],
) -> Optional[Tuple[TableElement, Set[Optional[str]]]]:
    """
    Return the table for PowerPoint with the ids of the cells whose text is in it, or None if this is not possible.

    Args:
        boxes: Ids of the cells that are boxes. The others stay shapes.
        plain: Ids of the boxes whose text can be in the table
    """
    _add_own_lines(table, grid, boxes)
    done: Set[Optional[str]] = set()
    result = TableElement(
        id=table.shape.id, x=table.shape.x, y=table.shape.y,
        columns=[end - start for start, end in zip(grid.xs, grid.xs[1:])],
        rows=[end - start for start, end in zip(grid.ys, grid.ys[1:])], shadow=table.shape.style.shadow,
    )
    for index, area in enumerate(table.areas):
        slots = [(r, c) for r, row in enumerate(grid.slots) for c, slot in enumerate(row) if slot == index]
        if not slots:
            return None
        (top, left), (bottom, right) = slots[0], slots[-1]
        is_cell = area.kind == "cell"
        label = area.shape.label if not is_cell or area.shape.id in plain else None
        if label:
            label = fit_table_cell(
                label, table.shape.x + area.x - area.shape.x, table.shape.y + area.y - area.shape.y, area.w, area.h
            )
            if label is None and not is_cell:
                return None
        if is_cell and area.shape.id in plain and (label or not area.shape.label):
            done.add(area.shape.id)
        result.cells.append(TableCell(
            row=top, column=left, row_span=bottom - top + 1, column_span=right - left + 1,
            style=_find_fill(table, area, boxes), label=label,
            top=grid.across[top][left], left=grid.down[top][left],
            bottom=grid.across[bottom + 1][left], right=grid.down[top][right + 1],
        ))
    return result, done


def _split_row(row: _Row) -> None:
    """Give the title and the cells of a row their own fills, for tables that stay shapes."""
    title, shape = row.title, row.shape
    if title is None or shape.style.fill is None and row.fill.fill is None:
        return
    lines = [replace(part, fill=None) for part in shape.parts if part.stroke]
    if not shape.parts:
        outline = corner_box(0.0, 0.0, shape.w, shape.h, 0.0, 0.0, 0.0)
        lines = [VectorPart(outline, None, SHAPE_STROKE, shape.style.stroke_width)]
    is_upright = title.h < shape.h
    x, y = (0.0, title.h) if is_upright else (title.w, 0.0)
    boxes = ((0.0, 0.0, title.w, title.h, SHAPE_FILL), (x, y, shape.w - x, shape.h - y, row.fill.fill))
    shape.parts = [
        VectorPart(corner_box(left, top, w, h, 0.0, 0.0, 0.0), fill)
        for left, top, w, h, fill in boxes if fill and w > 0 and h > 0 and (fill != SHAPE_FILL or shape.style.fill)
    ] + lines


def _join_lines(grid: _Grid, table: _Table) -> List[ConnectorElement]:
    """The lines between cells, for tables that stay shapes. All others belong to one of the shapes."""
    def is_inside(first: Optional[int], second: Optional[int]) -> bool:
        return first != second and all(
            index is None or table.areas[index].kind != "title" for index in (first, second)
        )

    runs: List[Tuple[Style, float, float, float, float]] = []

    def add(line: Style, x0: float, y0: float, x1: float, y1: float) -> None:
        if runs and runs[-1][0] == line and runs[-1][3:] == (x0, y0) and (runs[-1][1] == x1 or runs[-1][2] == y1):
            x0, y0 = runs.pop()[1:3]
        runs.append((line, x0, y0, x1, y1))

    rows, columns = len(grid.slots), len(grid.slots[0])
    for row in range(1, rows):
        for column in range(columns):
            line = grid.across[row][column]
            if line and is_inside(grid.slots[row - 1][column], grid.slots[row][column]):
                add(line, grid.xs[column], grid.ys[row], grid.xs[column + 1], grid.ys[row])
    for column in range(1, columns):
        for row in range(rows):
            line = grid.down[row][column]
            if line and is_inside(grid.slots[row][column - 1], grid.slots[row][column]):
                add(line, grid.xs[column], grid.ys[row], grid.xs[column], grid.ys[row + 1])
    x, y = table.shape.x, table.shape.y
    return [
        ConnectorElement(points=[(x + x0, y + y0), (x + x1, y + y1)], style=line) for line, x0, y0, x1, y1 in runs
    ]


def convert_tables(items: List[Item], cells: List[ET._Element], outlines: Dict[str, Outline]) -> List[Item]:
    """
    Replace the shapes of tables by tables of PowerPoint. Other tables get the lines between their cells.

    Args:
        items: The cells that are drawn, from back to front, and what is drawn for them
        cells: All cells of the page
        outlines: The outlines of the shapes, by the id of their cell
    """
    parents = {cell.get("id"): cell.get("parent") for cell in cells}
    shapes = {
        cell.get("id"): elements for cell, elements in items
        if cell.get("id") and isinstance(elements[0], ShapeElement)
    }
    linked = {cell.get(end) for cell in cells if cell.get("edge") == "1" for end in ("source", "target")}
    has_tooltip = {cell.get("id") for cell in cells if cell.get("tooltip")}
    contents: Dict[str, List[str]] = {}
    for cell, _ in items:
        contents.setdefault(cell.get("parent"), []).append(cell.get("id"))
    positions = {cell.get("id"): index for index, (cell, _) in enumerate(items)}

    def get_containers(name: Optional[str]) -> List[Optional[str]]:
        """The shapes that a cell is in, from the inside."""
        result = []
        name, seen = parents.get(name), set()
        while name is not None and name not in seen:
            seen.add(name)
            if name in shapes:
                result.append(name)
            name = parents.get(name)
        return result

    def is_covered(table_id: Optional[str]) -> bool:
        """Whether something else in the same container is in front of a table, which will be in front of them all."""
        containers = get_containers(table_id)
        if not containers:
            return False
        table = shapes[table_id][0]
        for name, (shape, *_) in shapes.items():
            others = [name, *get_containers(name)] if positions[name] > positions[table_id] else []
            if containers[-1] in others and table_id not in others and (
                shape.x < table.x + table.w and table.x < shape.x + shape.w
                and shape.y < table.y + table.h and table.y < shape.y + shape.h
            ):
                return True
        return False

    replaced: Dict[str, TableElement] = {}
    removed: Set[str] = set()
    for table_id, (shape, *_) in shapes.items():
        outline = outlines.get(table_id)
        if outline is None or outline.shape_type != "table" or outline.style.get("childLayout") != "tableLayout":
            continue
        rows = [row for row in contents.get(table_id, []) if row in shapes]
        inner = [cell for row in rows for cell in contents.get(row, []) if cell in shapes]
        if not inner:
            continue
        table = _read(shape, outline, {
            parent: [(shapes[child][0], outlines[child]) for child in contents.get(parent, []) if child in shapes]
            for parent in (table_id, *rows)
        })
        stripes = _make_stripes(table)
        grid = _make_grid(table)
        if grid is None:
            shapes[table_id] += stripes
            continue
        lines = _join_lines(grid, table)
        members = {*rows, *inner}
        boxes = {
            name for name in inner if _is_box(shapes[name][0], outlines[name], ("partialrectangle", "rectangle", ""))
            and len(shapes[name]) == 1 and shapes[name][0].style.shadow is None
        }
        plain = {name for name in boxes if _has_plain_text(shapes[name][0]) and name not in has_tooltip}
        frames = [(table_id, ("table",)), *((name, ("tablerow", "partialrectangle")) for name in rows)]
        is_simple = (
            not members & linked and not has_tooltip & set(rows)  # Rows of PowerPoint are no objects of their own
            and all(len(shapes[name]) == 1 for name, _ in frames)
            and all(_is_box(shapes[name][0], outlines[name], types) for name, types in frames)
            and all(_has_plain_text(shapes[name][0]) and _has_plain_fill(shapes[name][0]) for name, _ in frames)
            and all(shapes[name][0].style.shadow is None for name in rows)
            # Mostly a table, and not lanes for other shapes
            and 2 * sum(not contents.get(name) for name in plain) >= len(inner)
            and not is_covered(table_id)
        )
        built = _build(table, grid, boxes, plain) if is_simple else None
        if built and 2 * len(built[1]) >= len(inner):
            replaced[table_id], done = built
            removed |= {*rows, *done}
            for name in boxes - done:
                # The table draws the box, and the shape has the text
                shapes[name][0].style, shapes[name][0].parts = Style(), []
        else:
            shapes[table_id] += [*stripes, *lines]
            own_lines = []
            for index, row in enumerate(table.rows):
                _split_row(row)
                own_lines += [(row.shape.id, line) for line in _grid_lines_of_row(table, index)]
                for area in table.areas:
                    if area.has_grid_lines and area.row == index:
                        own_lines += [(area.shape.id, line) for line in _find_grid_lines(table, area, False)]
            # The last one at the same place hides the others, unless it is clear
            front = {(line[1:], line[0].stroke_opacity < 1): (name, line) for name, line in own_lines}
            for name, (style, x0, y0, x1, y1) in front.values():
                points = [(shape.x + x0, shape.y + y0), (shape.x + x1, shape.y + y1)]
                shapes[name].append(ConnectorElement(points=points, style=style))
    return [
        (cell, [replaced[cell.get("id")]] if cell.get("id") in replaced else elements)
        for cell, elements in items if cell.get("id") not in removed
    ]
