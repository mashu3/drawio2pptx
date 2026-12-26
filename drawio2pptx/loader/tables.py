"""
Turns the tables of draw.io into tables of PowerPoint.

draw.io draws a table as a box with rows and cells inside. Where a table of PowerPoint cannot do the same,
such as with connectors to single rows, it stays a group of shapes, and only gets the lines between its cells.
"""
from dataclasses import dataclass, field, replace
from typing import Dict, List, Mapping, Optional, Set, Tuple

from lxml import etree as ET

from ..data.shapes import shape_size
from ..geom.perimeter import Outline
from ..model.intermediate import (
    ConnectorElement, Element, ShapeElement, Style, TableCell, TableElement, Transform,
)
from .color import ColorParser
from .labels import fit_table_cell

Item = Tuple[ET._Element, List[Element]]

_TOLERANCE = 0.5  # Edges that are closer (px) are the same
_SIDES = ("top", "left", "bottom", "right")


@dataclass
class _Row:
    shape: ShapeElement
    style: Mapping[str, str]
    is_filled: bool = False  # Hides the lines of the table behind it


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
        table.rows.append(_Row(row, row_outline.style, _is_opaque(row)))
        size = shape_size("tablerow", row_outline.style, "startSize") if row_outline.shape_type == "tablerow" else 0.0
        areas = []
        if size > 0:
            areas.append(_title_area("row-title", row, row_outline.style, size, row.x - shape.x, row.y - shape.y))
        for cell, cell_outline in children.get(row.id, []):
            areas.append(_Area("cell", cell.x - shape.x, cell.y - shape.y, cell.w, cell.h, cell, cell_outline.style))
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
        if len(areas) == 2 and all(_is_opaque(area.shape) or table.rows[area.row].is_filled for area in areas):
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


def _add_own_lines(table: _Table, grid: _Grid) -> None:
    """Add the lines that rows and cells have themselves. They are in front of the ones of the table."""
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

    for index, row in enumerate(table.rows):
        surround(row.shape.x - table.shape.x, row.shape.y - table.shape.y, row.shape, row.style)
        for area in table.areas:
            if area.kind == "cell" and area.row == index:
                surround(area.x, area.y, area.shape, area.style)


def _is_plain(shape: ShapeElement) -> bool:
    """Whether a shape is a box that a cell of a table can look like."""
    style, label = shape.style, shape.label
    return (
        shape.preset == "rect" and shape.transform == Transform() and shape.picture is None and shape.link is None
        and style.gradient_color is None and style.fill_pattern is None and style.shadow is None
        and not shape.texts and (label is None or label.inside and label.border is None)
    )


def _find_fill(table: _Table, area: _Area) -> Tuple[Optional[str], float]:
    """Color and opacity of what is behind the text of an area."""
    shape = table.shape
    if area.kind == "title":
        return shape.style.fill, shape.style.fill_opacity
    row = table.rows[area.row].shape
    for owner in (area.shape, row):
        if owner.style.fill:
            return owner.style.fill, owner.style.fill_opacity
    if area.kind == "cell":
        stripes = [("Row", area.row)]
        siblings = [other for other in table.areas if other.kind == "cell" and other.row == area.row]
        stripes.append(("Column", siblings.index(area)))
        for name, index in stripes:
            color = ColorParser().parse(table.style.get(f"{'even' if index % 2 else 'odd'}{name}Color"))
            if color:
                return color, shape.style.fill_opacity
    return (shape.header.body_fill if shape.header else shape.style.fill), shape.style.fill_opacity


def _build(table: _Table, grid: _Grid) -> Optional[TableElement]:
    """Return the table for PowerPoint, or None if it cannot show the content."""
    _add_own_lines(table, grid)
    result = TableElement(
        id=table.shape.id, x=table.shape.x, y=table.shape.y,
        columns=[end - start for start, end in zip(grid.xs, grid.xs[1:])],
        rows=[end - start for start, end in zip(grid.ys, grid.ys[1:])],
    )
    for index, area in enumerate(table.areas):
        slots = [(r, c) for r, row in enumerate(grid.slots) for c, slot in enumerate(row) if slot == index]
        if not slots:
            return None
        (top, left), (bottom, right) = slots[0], slots[-1]
        label = area.shape.label
        if label:
            label = fit_table_cell(
                label, table.shape.x + area.x - area.shape.x, table.shape.y + area.y - area.shape.y, area.w, area.h
            )
            if label is None:
                return None
        fill, opacity = _find_fill(table, area)
        result.cells.append(TableCell(
            row=top, column=left, row_span=bottom - top + 1, column_span=right - left + 1,
            fill=fill, fill_opacity=opacity, label=label,
            top=grid.across[top][left], left=grid.down[top][left],
            bottom=grid.across[bottom + 1][left], right=grid.down[top][right + 1],
        ))
    return result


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
        items: The cells that are drawn, and what is drawn for them
        cells: All cells of the page
        outlines: The outlines of the shapes, by the id of their cell
    """
    parents = {cell.get("id"): cell.get("parent") for cell in cells}
    shapes = {cell.get("id"): elements for cell, elements in items if isinstance(elements[0], ShapeElement)}
    linked = {cell.get(end) for cell in cells if cell.get("edge") == "1" for end in ("source", "target")}
    has_tooltip = {cell.get("id") for cell in cells if cell.get("tooltip")}
    contents: Dict[str, List[str]] = {}
    for cell, _ in items:
        contents.setdefault(cell.get("parent"), []).append(cell.get("id"))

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
        grid = _make_grid(table)
        if grid is None:
            continue
        lines = _join_lines(grid, table)
        ancestor = parents.get(table_id)
        while ancestor is not None and ancestor not in shapes:
            ancestor = parents.get(ancestor)
        members = {*rows, *inner}
        is_simple = (
            ancestor is None  # PowerPoint has no tables inside groups
            and not members & (linked | has_tooltip)  # Only whole tables can have connectors and descriptions
            and all(content in shapes for row in (table_id, *rows) for content in contents.get(row, []))
            and not any(contents.get(cell) for cell in inner)
            and all(len(shapes[name]) == 1 and _is_plain(shapes[name][0]) for name in (table_id, *members))
            and not shape.parts and not any(outlines[name].style.get("glass") == "1" for name in members)
            and all(outlines[name].shape_type in ("tablerow", "partialrectangle") for name in rows)
            and all(outlines[name].shape_type in ("partialrectangle", "rectangle", "") for name in inner)
        )
        element = _build(table, grid) if is_simple else None
        if element:
            replaced[table_id] = element
            removed |= members
        else:
            shapes[table_id] += lines
    return [
        (cell, [replaced[cell.get("id")]] if cell.get("id") in replaced else elements)
        for cell, elements in items if cell.get("id") not in removed
    ]
