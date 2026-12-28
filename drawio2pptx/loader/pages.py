"""
Reads draw.io files and returns their pages as XML.
"""
import base64
import copy
import html as html_module
import json
import zlib
from pathlib import Path
from typing import Dict, List, NamedTuple, Optional
from urllib.parse import unquote

from lxml import etree as ET

from ..logger import ConversionLogger
from ..untrusted import clean_text, inflate, parse_xml
from .files import read_root
from .placeholders import fill_in_placeholders


# How draw.io refers to a page: this and its id
_PAGE_REFERENCE = "data:page/id,"

_MAX_DEPTH = 100  # Of shapes in others, layers included


class PageXml(NamedTuple):
    """The <mxGraphModel> elements of a page, and of the page that is drawn behind it if there is one."""

    model: ET.Element
    background: Optional[ET.Element] = None


def _unwrap_objects(mgm_root: ET.Element) -> None:
    """
    Copy id, label, link and tooltip to the cell of shapes with a link, tooltip or custom data.
    draw.io stores these as <UserObject id="…" label="…"><mxCell …/></UserObject>.
    """
    for wrapper in mgm_root.iter("UserObject", "object"):
        cell = wrapper.find("mxCell")
        if cell is not None:
            cell.set("id", wrapper.get("id", ""))
            cell.set("value", wrapper.get("label", ""))
            for key in ("link", "tooltip"):
                if wrapper.get(key):
                    cell.set(key, wrapper.get(key))


def _remove_deeply_nested_cells(mgm_root: ET.Element, logger: Optional[ConversionLogger]) -> None:
    """Remove cells in more containers than people nest, which would take too long and too much memory."""
    cells = list(mgm_root.iter("mxCell"))
    parents = {cell.get("id"): cell.get("parent") for cell in cells}

    def is_too_deep(cell: ET.Element) -> bool:
        seen, parent = set(), cell.get("parent")
        while parent in parents and parent not in seen:
            seen.add(parent)
            if len(seen) > _MAX_DEPTH:
                return True
            parent = parents[parent]
        return False

    deep = [cell for cell in cells if is_too_deep(cell)]
    for cell in deep:
        cell.getparent().remove(cell)
    if deep and logger:
        logger.warning(f"{len(deep)} shapes were left out, because they are in more than {_MAX_DEPTH} others")


def _hide_collapsed_contents(mgm_root: ET.Element) -> None:
    """Remove what is inside collapsed containers. Connectors to it end at the container instead, as in draw.io."""
    cells = list(mgm_root.iter("mxCell"))
    parents = {cell.get("id"): cell.get("parent") for cell in cells}
    collapsed = {cell.get("id") for cell in cells if cell.get("collapsed") == "1" and cell.get("parent") not in (None, "0")}
    if not collapsed:
        return

    def find_container(cell_id: Optional[str]) -> Optional[str]:
        """The outermost collapsed container that a cell is in."""
        container, seen = None, {cell_id}
        while (cell_id := parents.get(cell_id)) and cell_id not in seen:
            seen.add(cell_id)
            container = cell_id if cell_id in collapsed else container
        return container

    for cell in cells:
        if find_container(cell.get("id")):
            cell.getparent().remove(cell)
            continue
        for end in ("source", "target"):
            container = find_container(cell.get(end))
            if container:
                cell.set(end, container)


def _remove_hidden_cells(mgm_root: ET.Element) -> None:
    """Remove hidden layers and shapes, their contents, and the connectors attached to them."""
    cells = list(mgm_root.iter("mxCell"))
    hidden = {cell.get("id") for cell in cells if cell.get("visible") == "0"}
    if not hidden:
        return
    found = True
    while found:
        found = {
            cell.get("id") for cell in cells
            if any(cell.get(key) in hidden for key in ("parent", "source", "target"))
        } - hidden
        hidden |= found
    for cell in cells:
        if cell.get("id") in hidden:
            cell.getparent().remove(cell)


def _parse_page_text(text: str, logger: Optional[ConversionLogger] = None) -> Optional[ET.Element]:
    """
    Read a page stored as text: plain XML, or compressed XML (raw deflate of URL-encoded
    XML in Base64), which draw.io writes when "Compressed" is on. Returns None if unreadable.
    """
    try:
        if text.startswith("&lt;"):
            text = html_module.unescape(text)
        if not text.startswith("<"):
            text = unquote(inflate(base64.b64decode(text)).decode("utf-8"))
        page = parse_xml(text)
    except (ValueError, zlib.error, ET.ParseError) as e:
        if logger:
            logger.debug(f"Failed to read page: {e}")
        return None
    if page.tag == "mxGraphModel":
        return page
    nested = page.find(".//mxGraphModel")
    return page if nested is None else nested


def _read_variables(root: ET.Element) -> Dict[str, str]:
    """The variables of a file, which its labels can show."""
    try:
        variables = json.loads(root.get("vars") or "{}")
    except ValueError:
        return {}
    return {clean_text(name): clean_text(str(value)) for name, value in variables.items()} if isinstance(variables, dict) else {}


def _copy_background(page: ET.Element, pages: List[ET.Element]) -> Optional[ET.Element]:
    """Return a copy of the page that another one has as its background image."""
    try:
        source = str(json.loads(page.get("backgroundImage") or "null")["src"])
    except (ValueError, TypeError, KeyError):
        return None
    if not source.startswith(_PAGE_REFERENCE):
        return None
    wanted = source[len(_PAGE_REFERENCE):].strip()
    found = next((other for other in pages if other.get("diagramId") == wanted), None)
    return None if found is None or found is page else copy.deepcopy(found)


def read_pages(path: Path, logger: Optional[ConversionLogger] = None) -> List[PageXml]:
    """
    Load draw.io file and return list of diagrams

    Args:
        path: File path

    Returns:
        List of pages (corresponding to each diagram), empty if the file has none.
        They get the id and name of their diagram as "diagramId" and "diagramName".
    """
    root = read_root(path.read_bytes())

    diagrams = []
    # Process <diagram> elements
    for d in root.findall(".//diagram"):
        mgm = d.find(".//mxGraphModel")
        if mgm is None and (d.text or "").strip():
            mgm = _parse_page_text(d.text.strip(), logger)
            if mgm is None:
                if logger:
                    logger.warning(f"Page '{d.get('name') or len(diagrams) + 1}' could not be read")
                # Keep an empty page, so that the other pages keep their numbers
                mgm = ET.Element("mxGraphModel")
        if mgm is not None:
            mgm.set("diagramId", d.get("id", ""))
            mgm.set("diagramName", d.get("name", ""))
            diagrams.append(mgm)

    # If <diagram> tag is not present
    if not diagrams:
        mgm_global = root.find(".//mxGraphModel")
        if mgm_global is not None:
            diagrams.append(mgm_global)
        elif root.tag == "mxGraphModel" or root.find(".//mxCell") is not None:
            diagrams.append(root)

    pages = [PageXml(diagram, _copy_background(diagram, diagrams)) for diagram in diagrams]
    for number, page in enumerate(pages, 1):
        # A page in the background shows the name and number of the page in front of it
        variables = {
            **_read_variables(root), "pagenumber": str(number), "pagecount": str(len(diagrams)),
            "page": page.model.get("diagramName") or f"Page-{number}",
        }
        for diagram in page:
            if diagram is not None:
                _unwrap_objects(diagram)
                fill_in_placeholders(diagram, variables)
                _remove_deeply_nested_cells(diagram, logger)
                _remove_hidden_cells(diagram)
                _hide_collapsed_contents(diagram)
    return pages
