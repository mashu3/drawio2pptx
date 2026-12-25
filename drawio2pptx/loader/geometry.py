"""
Where the cells of a page are, and the order they are drawn in.
"""
from typing import Dict, List, Optional

from lxml import etree as ET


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


def find_cell(cell_id: Optional[str], mgm_root: ET.Element) -> Optional[ET.Element]:
    return next((cell for cell in mgm_root.iter("mxCell") if cell.get("id") == cell_id), None)


def get_parent_position(parent_id: Optional[str], mgm_root: ET.Element) -> tuple[float, float]:
    """Absolute position of the parent of a cell. The layers ("0" and "1") are at the origin."""
    if not parent_id or parent_id in ("0", "1"):
        return (0.0, 0.0)
    parent_cell = find_cell(parent_id, mgm_root)
    rect = parse_geometry(parent_cell) if parent_cell is not None else None
    if rect is None:
        return (0.0, 0.0)
    return get_absolute_position(parent_cell, rect[0], rect[1], mgm_root)


def get_absolute_position(cell: ET.Element, x: float, y: float, mgm_root: ET.Element) -> tuple[float, float]:
    """
    Absolute position of a cell from the x and y of its geometry.

    These count from the parent in px or, if the geometry is relative, as fractions of the
    parent's size plus an offset in px. (Labels of connectors are placed along the line instead.)
    """
    parent_id = cell.get("parent")
    parent_x, parent_y = get_parent_position(parent_id, mgm_root)
    geometry = cell.find("mxGeometry")
    parent = find_cell(parent_id, mgm_root)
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
    page_width = mgm_root.attrib.get("pageWidth")
    page_height = mgm_root.attrib.get("pageHeight")
    page_scale_str = mgm_root.attrib.get("pageScale") or mgm_root.attrib.get("scale")
    page_scale = 1.0
    if page_scale_str:
        try:
            page_scale = float(page_scale_str)
            if page_scale <= 0:
                page_scale = 1.0
        except ValueError:
            page_scale = 1.0

    if page_width and page_height:
        try:
            width = float(page_width)
            height = float(page_height)
            # diagrams.net stores pageWidth/pageHeight in "page units" and uses pageScale
            # to derive the effective canvas size. Without this, diagrams authored with
            # pageScale != 1 can appear shifted/clipped in PowerPoint.
            return (width * page_scale, height * page_scale)
        except ValueError:
            pass

    return (None, None)
