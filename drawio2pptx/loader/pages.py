"""
Reads .drawio and .xml files and returns their pages as XML.
"""
import base64
import html as html_module
import zlib
from pathlib import Path
from typing import List, Optional
from urllib.parse import unquote

from lxml import etree as ET

from ..logger import ConversionLogger


def _unwrap_objects(mgm_root: ET.Element) -> None:
    """
    Copy id, label and link to the cell of shapes with a link, tooltip or custom data.
    draw.io stores these as <UserObject id="…" label="…"><mxCell …/></UserObject>.
    """
    for wrapper in mgm_root.iter("UserObject", "object"):
        cell = wrapper.find("mxCell")
        if cell is not None:
            cell.set("id", wrapper.get("id", ""))
            cell.set("value", wrapper.get("label", ""))
            if wrapper.get("link"):
                cell.set("link", wrapper.get("link"))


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
            text = unquote(zlib.decompress(base64.b64decode(text), -15).decode("utf-8"))
        page = ET.fromstring(text)
    except (ValueError, zlib.error, ET.ParseError) as e:
        if logger:
            logger.debug(f"Failed to read page: {e}")
        return None
    if page.tag == "mxGraphModel":
        return page
    nested = page.find(".//mxGraphModel")
    return page if nested is None else nested


def read_pages(path: Path, logger: Optional[ConversionLogger] = None) -> List[ET.Element]:
    """
    Load draw.io file and return list of diagrams

    Args:
        path: File path

    Returns:
        List of mxGraphModel elements (corresponding to each diagram), empty if the file has none
    """
    tree = ET.parse(path)
    root = tree.getroot()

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
            diagrams.append(mgm)

    # If <diagram> tag is not present
    if not diagrams:
        mgm_global = root.find(".//mxGraphModel")
        if mgm_global is not None:
            diagrams.append(mgm_global)
        elif root.tag == "mxGraphModel" or root.find(".//mxCell") is not None:
            diagrams.append(root)

    for diagram in diagrams:
        _unwrap_objects(diagram)
        _remove_hidden_cells(diagram)
    return diagrams
