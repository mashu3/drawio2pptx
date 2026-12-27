"""
Where the cells of a page are, and the order they are drawn in.
"""
import math
from typing import Dict, List, Optional, Set

from lxml import etree as ET

from ..numbers import parse_number

# Positions and sizes (px) that are larger are broken. PowerPoint cannot open files with much larger ones.
_MAX_LENGTH = 100000.0


def repair_geometry(page: ET.Element) -> None:
    """Make positions and sizes in a broken diagram usable, and take cells that contain themselves out of each other."""
    for element in page.iter("mxGeometry", "mxPoint"):
        for name in ("x", "y", "width", "height"):
            # Positions that are parts of the size of something else would become much larger
            is_part = element.get("relative") == "1" and name in ("x", "y")
            limit = _MAX_LENGTH / 10 if is_part else _MAX_LENGTH
            value = parse_number(element.get(name)) if element.get(name) else 0.0
            if value is None:
                del element.attrib[name]
            elif abs(value) > limit:
                element.set(name, str(math.copysign(limit, value)))
    cells: Dict[Optional[str], ET.Element] = {}
    for cell in page.iter("mxCell"):
        cells.setdefault(cell.get("id"), cell)
    done: Set[Optional[str]] = set()
    for cell_id in cells:
        path = []
        while cell_id in cells and cell_id not in done:
            done.add(cell_id)
            path.append(cell_id)
            cell_id = cells[cell_id].get("parent")
        if cell_id in path:
            cells[path[-1]].attrib.pop("parent", None)


def parse_geometry(cell: ET.Element) -> Optional[tuple[float, float, float, float]]:
    """Parse (x, y, width, height) from mxGeometry. Returns None if missing or invalid."""
    geo = cell.find(".//mxGeometry")
    if geo is None:
        return None
    try:
        x = float(geo.attrib.get("x", "0") or 0)
        y = float(geo.attrib.get("y", "0") or 0)
        w = float(geo.attrib.get("width", "0") or 0)
        h = float(geo.attrib.get("height", "0") or 0)
        return (x, y, w, h)
    except ValueError:
        return None


class PageCells:
    """Finds the cells of a page by their id, or by the id of their parent."""

    def __init__(self, page: ET.Element):
        self.page = page
        self._by_id: Dict[Optional[str], ET.Element] = {}
        self._by_parent: Dict[Optional[str], List[ET.Element]] = {}
        for cell in page.iter("mxCell"):
            # The first one counts if an id is repeated
            self._by_id.setdefault(cell.get("id"), cell)
            self._by_parent.setdefault(cell.get("parent"), []).append(cell)

    def find(self, cell_id: Optional[str]) -> Optional[ET.Element]:
        return self._by_id.get(cell_id)

    def find_children(self, parent_id: str) -> List[ET.Element]:
        return self._by_parent.get(parent_id, [])


def get_parent_position(parent_id: Optional[str], cells: PageCells) -> tuple[float, float]:
    """Absolute position of the parent of a cell. The layers ("0" and "1") are at the origin."""
    if not parent_id or parent_id in ("0", "1"):
        return (0.0, 0.0)
    parent_cell = cells.find(parent_id)
    rect = parse_geometry(parent_cell) if parent_cell is not None else None
    if rect is None:
        return (0.0, 0.0)
    return get_absolute_position(parent_cell, rect[0], rect[1], cells)


def get_absolute_position(cell: ET.Element, x: float, y: float, cells: PageCells) -> tuple[float, float]:
    """
    Absolute position of a cell from the x and y of its geometry.

    These count from the parent in px or, if the geometry is relative, as fractions of the
    parent's size plus an offset in px. (Labels of connectors are placed along the line instead.)
    """
    parent_id = cell.get("parent")
    parent_x, parent_y = get_parent_position(parent_id, cells)
    geometry = cell.find("mxGeometry")
    parent = cells.find(parent_id)
    if geometry is not None and geometry.get("relative") == "1" and parent is not None and parent.get("edge") != "1":
        _, _, width, height = parse_geometry(parent) or (0.0, 0.0, 0.0, 0.0)
        offset = geometry.find('mxPoint[@as="offset"]')
        offset_x, offset_y = (
            float(offset.get(key) or 0) if offset is not None else 0.0 for key in ("x", "y")
        )
        x, y = x * width + offset_x, y * height + offset_y
    return (parent_x + x, parent_y + y)


def get_draw_order(mgm_root: ET.Element) -> tuple[List[ET.Element], Dict[str, int]]:
    """
    Collect the cells of a page and the order draw.io paints them in: a shape, then its children.
    Returns (cells, cell_order).
    """
    cells = list(mgm_root.findall(".//mxCell"))
    cell_by_id: Dict[str, ET.Element] = {}
    document_order: Dict[str, int] = {}
    children_by_parent: Dict[str, List[str]] = {}
    for idx, cell in enumerate(cells):
        cid = cell.attrib.get("id")
        if cid is None:
            continue
        if cid not in cell_by_id:
            cell_by_id[cid] = cell
        if cid not in document_order:
            document_order[cid] = idx
        parent_id = cell.attrib.get("parent")
        if parent_id:
            children_by_parent.setdefault(parent_id, []).append(cid)
    draw_order_ids: List[str] = []
    visited: set[str] = set()

    def _append_draw_order(parent_id: str) -> None:
        for cid in children_by_parent.get(parent_id, []):
            if cid in visited:
                continue
            visited.add(cid)
            cell = cell_by_id.get(cid)
            if cell is None:
                continue
            if cell.attrib.get("vertex") == "1" or cell.attrib.get("edge") == "1":
                draw_order_ids.append(cid)
            _append_draw_order(cid)

    if "0" in children_by_parent:
        _append_draw_order("0")
    elif "1" in children_by_parent:
        _append_draw_order("1")
    if not draw_order_ids:
        for cid, _ in sorted(document_order.items(), key=lambda x: x[1]):
            cell = cell_by_id.get(cid)
            if cell is None:
                continue
            if cell.attrib.get("vertex") == "1" or cell.attrib.get("edge") == "1":
                draw_order_ids.append(cid)
    cell_order: Dict[str, int] = {cid: idx for idx, cid in enumerate(draw_order_ids)}
    return (cells, cell_order)


def extract_page_size(mgm_root: ET.Element) -> tuple:
    """
    Extract page size

    Returns:
        (width, height) tuple (px), or (None, None)
    """
    width, height = (parse_number(mgm_root.get(name)) for name in ("pageWidth", "pageHeight"))
    if width is None or height is None:
        return (None, None)
    # The size is in units of the page. Without the scale, the diagram would be moved or cut off.
    scale = parse_number(mgm_root.get("pageScale") or mgm_root.get("scale"))
    return (width * scale, height * scale) if scale is not None and scale > 0 else (width, height)
