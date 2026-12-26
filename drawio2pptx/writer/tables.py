"""
Writes tables.
"""
from lxml import etree as ET

from ..config import ConversionConfig
from ..geom.units import px_to_emu
from ..model.intermediate import Style, TableCell, TableElement
from .text import ANCHOR, VERTICAL, write_paragraphs
from .xml import a, add_shadow, add_shape_fill, write_line


def _format_cell(cell, data: TableCell) -> None:
    """Set the space around the text, the lines and the fill of a cell."""
    properties = cell._tc.get_or_add_tcPr()
    label = data.label
    for side, inset in zip("TLBR", label.insets if label else (0.0, 0.0, 0.0, 0.0)):
        properties.set(f"mar{side}", str(int(px_to_emu(inset))))
    if label:
        properties.set("anchor", ANCHOR[label.vertical_align])
        if label.vertical:
            properties.set("vert", "vert270")
        elif label.direction in VERTICAL:
            properties.set("vert", VERTICAL[label.direction])
    # Without a line of its own, a side gets a black one
    for tag, line in (("lnL", data.left), ("lnR", data.right), ("lnT", data.top), ("lnB", data.bottom)):
        write_line(ET.SubElement(properties, a(tag)), line or Style())
    add_shape_fill(properties, data.style)


def add_table(shapes, table: TableElement, config: ConversionConfig):
    """Add a table to a slide. Connectors can be attached to it as to a rectangle."""
    frame = shapes.add_table(
        len(table.rows), len(table.columns),
        *map(px_to_emu, (table.x, table.y, sum(table.columns), sum(table.rows))),
    )
    if table.id:
        frame.name = f"drawio2pptx:table:{table.id}"
    grid = frame.table
    # Without a style, only the lines and fills of the cells are drawn
    properties = grid._tbl.tblPr
    properties.attrib.clear()
    for child in list(properties):
        properties.remove(child)
    if table.shadow:
        add_shadow(ET.SubElement(properties, a("effectLst")), table.shadow)
    for column, width in zip(grid.columns, table.columns):
        column.width = px_to_emu(width)
    for row, height in zip(grid.rows, table.rows):
        row.height = px_to_emu(height)

    for data in table.cells:
        first = grid.cell(data.row, data.column)
        if data.row_span > 1 or data.column_span > 1:
            first.merge(grid.cell(data.row + data.row_span - 1, data.column + data.column_span - 1))
        for row in range(data.row, data.row + data.row_span):
            for column in range(data.column, data.column + data.column_span):
                _format_cell(grid.cell(row, column), data)
        if data.label:
            write_paragraphs(first.text_frame, data.label, config)
    for paragraph in grid._tbl.iter(a("p")):
        if not len(paragraph):
            # Empty text also makes rows higher if it is large
            ET.SubElement(paragraph, a("endParaRPr"), sz="100")
    return frame
